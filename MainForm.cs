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
    private readonly ComboBox _cmbSheetId = new();
    private readonly Button _btnAddSheetProfile = new();
    private readonly Button _btnEditSheetProfile = new();
    private readonly Button _btnDeleteSheetProfile = new();
    private readonly TextBox _txtGoogleClientId = new();
    private readonly TextBox _txtGoogleClientSecret = new();
    private readonly TextBox _txtGoogleRefreshToken = new();
    private readonly Button _btnImportGoogleJson = new();
    private readonly Label _lblGoogleAuthStatus = new();
    private readonly Button _btnSaveSettings = new();
    private readonly Button _btnSaveIosConfig = new();
    private readonly Label _lblIosConfigStatus = new();
    private readonly Label _lblSettingsPath = new();

    // 软件更新页签内容
    private readonly CheckBox _chkAutoUpdate = new();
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
    private readonly CheckBox _chkScriptUpdateAll = new();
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
    private List<SheetProfile> _profiles = new();
    private SheetProfile? _activeProfile;
    private string _activeSheetId = "";
    private bool _loadingSheetProfiles;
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
            try { _dgvLocales.EndEdit(); } catch { /* 忽略无效输入 */ }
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

        AddSection("GoogleSheet 配置（选择使用的配置）/ Google 账号凭据（用于下载 GoogleSheet）");
        _cmbSheetId.DropDownStyle = ComboBoxStyle.DropDownList;
        _cmbSheetId.SelectedIndexChanged += CmbSheetId_SelectedIndexChanged;
        AddField("GoogleSheet 配置", _cmbSheetId);

        var profileBar = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Fill, WrapContents = false };
        _btnAddSheetProfile.Text = "新增配置...";
        _btnAddSheetProfile.AutoSize = true;
        _btnAddSheetProfile.Click += BtnAddSheetProfile_Click;
        _btnEditSheetProfile.Text = "编辑配置...";
        _btnEditSheetProfile.AutoSize = true;
        _btnEditSheetProfile.Click += BtnEditSheetProfile_Click;
        _btnDeleteSheetProfile.Text = "删除配置";
        _btnDeleteSheetProfile.AutoSize = true;
        _btnDeleteSheetProfile.Click += BtnDeleteSheetProfile_Click;
        profileBar.Controls.Add(_btnAddSheetProfile);
        profileBar.Controls.Add(_btnEditSheetProfile);
        profileBar.Controls.Add(_btnDeleteSheetProfile);
        AddFullRow(profileBar);

        _lblIosConfigStatus.AutoSize = true;
        _lblIosConfigStatus.ForeColor = Color.DimGray;
        AddFullRow(_lblIosConfigStatus);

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
            Text = "导入支持 OAuth 用户凭据 JSON (type = authorized_user，包含 client_id + client_secret + refresh_token)。",
        });

        AddFullRow(new Label
        {
            AutoSize = true,
            Font = new Font(Font, FontStyle.Bold),
            ForeColor = Color.FromArgb(0, 70, 130),
            Margin = new Padding(0, 8, 0, 2),
            Text = "OAuth 用户凭据 (authorized_user)",
        });
        _txtGoogleClientId.PlaceholderText = "xxxxx.apps.googleusercontent.com";
        _txtGoogleClientSecret.PlaceholderText = "GOCSPX-...";
        _txtGoogleRefreshToken.PlaceholderText = "1//...";
        AddField("OAuth client_id", _txtGoogleClientId);
        AddField("OAuth client_secret", _txtGoogleClientSecret);
        AddField("OAuth refresh_token", _txtGoogleRefreshToken);

        EventHandler googleCredTextChanged = (_, _) => UpdateGoogleAuthUiStatus();
        _txtGoogleClientId.TextChanged += googleCredTextChanged;
        _txtGoogleClientSecret.TextChanged += googleCredTextChanged;
        _txtGoogleRefreshToken.TextChanged += googleCredTextChanged;

        AddFullRow(new Label
        {
            AutoSize = true,
            ForeColor = Color.DimGray,
            Text = $"固定地址（无需填写）：token_uri = {GoogleFixed.TokenUri}（authorized_user refresh_token 使用此固定地址）；Drive 导出 API = {GoogleFixed.DriveExportApiBase}/{{fileId}}/export",
        }, 2);

        AddSection("软件更新");
        _chkAutoUpdate.Text = "启动时自动检查更新（发现新版本时弹出提示，弹窗可关闭）";
        _chkAutoUpdate.AutoSize = true;
        _chkAutoUpdate.Checked = true;
        AddFullRow(_chkAutoUpdate);

        _btnConfigCheckUpdate.Text = "检查更新";
        _btnConfigCheckUpdate.AutoSize = true;
        _btnConfigCheckUpdate.Click += BtnCheckUpdate_Click;
        AddFullRow(_btnConfigCheckUpdate);

        _lblCurrentVersion.AutoSize = true;
        _lblCurrentVersion.ForeColor = Color.DimGray;
        _lblCurrentVersion.Text = $"当前版本：v{UpdateService.CurrentVersionText}";
        AddFullRow(_lblCurrentVersion);

        _lblUpdateStatus.AutoSize = true;
        _lblUpdateStatus.ForeColor = Color.DimGray;
        _lblUpdateStatus.Text = "尚未检查更新";
        AddFullRow(_lblUpdateStatus);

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

    private void UpdateGoogleAuthUiStatus()
    {
        if (_lblGoogleAuthStatus.IsDisposed) return;
        bool oauth = OAuthFieldsComplete();
        bool oauthAny = !string.IsNullOrWhiteSpace(_txtGoogleClientId.Text)
                        || !string.IsNullOrWhiteSpace(_txtGoogleClientSecret.Text)
                        || !string.IsNullOrWhiteSpace(_txtGoogleRefreshToken.Text);
        if (oauth)
        {
            _lblGoogleAuthStatus.Text = "当前凭据：OAuth 用户凭据 (authorized_user)";
            _lblGoogleAuthStatus.ForeColor = Color.Green;
        }
        else if (oauthAny)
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

            bool looksServiceAccount = string.Equals(type, "service_account", StringComparison.OrdinalIgnoreCase)
                                       || (!string.IsNullOrWhiteSpace(key) && string.IsNullOrWhiteSpace(refreshToken));
            if (looksServiceAccount)
                throw new InvalidOperationException("该 JSON 是服务账号 (service_account) 凭据，当前版本仅支持 OAuth 用户凭据 (authorized_user)，请导入包含 client_id、client_secret、refresh_token 的 authorized_user JSON");

            if (string.IsNullOrWhiteSpace(clientId) || string.IsNullOrWhiteSpace(clientSecret) || string.IsNullOrWhiteSpace(refreshToken))
            {
                if (!string.IsNullOrWhiteSpace(clientId) || !string.IsNullOrWhiteSpace(clientSecret))
                    throw new InvalidOperationException("该 JSON 包含 client_id/client_secret 但缺少 refresh_token；请使用 authorized_user 格式（包含 client_id、client_secret、refresh_token）");
                throw new InvalidOperationException("不是有效的 Google OAuth 用户凭据 JSON（需要 authorized_user 的 client_id + client_secret + refresh_token）");
            }

            _txtGoogleClientId.Text = clientId;
            _txtGoogleClientSecret.Text = clientSecret;
            _txtGoogleRefreshToken.Text = refreshToken;
            UpdateGoogleAuthUiStatus();
            Log($"[配置] 已从 {dlg.FileName} 导入 Google OAuth 用户凭据 (authorized_user)（token_uri 使用固定地址 {GoogleFixed.TokenUri}）");
            _lblStatus.Text = "已导入 Google OAuth 用户凭据";
        }
        catch (Exception ex)
        {
            Warn("导入 Google 凭据 JSON 失败: " + ex.Message);
        }
    }

    private sealed class SheetProfileItem
    {
        public SheetProfile Profile { get; }
        public SheetProfileItem(SheetProfile profile) => Profile = profile;
        public override string ToString() => ProfileDisplayName(Profile.ReleaseNoteId, Profile.Alias);
    }

    private static string ProfileDisplayName(string? sheetId, string? alias = null)
    {
        var id = (sheetId ?? "").Trim();
        var name = (alias ?? "").Trim();
        if (name.Length > 0 && id.Length > 0) return $"{name} ({id})";
        if (name.Length > 0) return name;
        return id.Length > 0 ? id : "(未设置 GoogleSheet ID)";
    }

    private string ActiveProfileDisplayName()
    {
        var profile = ActiveProfile();
        return profile == null ? "(未选择配置)" : ProfileDisplayName(profile.ReleaseNoteId, profile.Alias);
    }

    private SheetProfile? ActiveProfile()
    {
        if (_activeProfile != null && _profiles.Contains(_activeProfile)) return _activeProfile;
        if (_profiles.Count == 0) return null;
        var id = SheetIdHelper.Extract(_activeSheetId);
        if (id.Length > 0)
        {
            var matched = _profiles.FirstOrDefault(p =>
                string.Equals(SheetIdHelper.Extract(p.ReleaseNoteId), id, StringComparison.OrdinalIgnoreCase));
            if (matched != null) return matched;
        }
        return _profiles[0];
    }

    private void SyncActiveProfile()
    {
        var profile = ActiveProfile();
        if (profile != null) profile.IosConfig = _iosConfig;
    }

    private void RebuildSheetProfileCombo()
    {
        _loadingSheetProfiles = true;
        try
        {
            _cmbSheetId.Items.Clear();
            foreach (var p in _profiles)
                _cmbSheetId.Items.Add(new SheetProfileItem(p));

            var active = ActiveProfile();
            _activeProfile = active;
            if (active != null)
            {
                _activeSheetId = active.ReleaseNoteId;
                active.IosConfig ??= new IosConfig();
                _iosConfig = active.IosConfig;
                for (int i = 0; i < _cmbSheetId.Items.Count; i++)
                {
                    if (_cmbSheetId.Items[i] is SheetProfileItem item && ReferenceEquals(item.Profile, active))
                    {
                        _cmbSheetId.SelectedIndex = i;
                        break;
                    }
                }
            }
            else
            {
                _activeSheetId = "";
                _cmbSheetId.SelectedIndex = -1;
                _iosConfig = new IosConfig();
            }
        }
        finally
        {
            _loadingSheetProfiles = false;
        }
        UpdateIosConfigUiStatus();
    }

    private void CmbSheetId_SelectedIndexChanged(object? sender, EventArgs e)
    {
        if (_loadingSheetProfiles) return;
        if (_cmbSheetId.SelectedItem is not SheetProfileItem item) return;
        if (ReferenceEquals(item.Profile, _activeProfile)) return;

        CommitGridEdits();
        CollectGridValuesToConfig();
        SyncActiveProfile();
        _activeProfile = item.Profile;
        _activeSheetId = item.Profile.ReleaseNoteId;
        _iosConfig = item.Profile.IosConfig ??= new IosConfig();
        RefreshPlanPromoDescFromConfig();
        UpdateIosConfigUiStatus();
        SaveSettingsFromUi();
        Log($"[配置] 已切换 GoogleSheet 配置: {ActiveProfileDisplayName()}");
    }

    private void BtnAddSheetProfile_Click(object? sender, EventArgs e)
    {
        if (!PromptSheetProfile(this, "新增 GoogleSheet 配置", "", "", out var input, out var alias)) return;
        var id = SheetIdHelper.Extract(input);
        if (id.Length == 0) { Warn("GoogleSheet ID 不能为空"); return; }
        if (_profiles.Any(p => string.Equals(SheetIdHelper.Extract(p.ReleaseNoteId), id, StringComparison.OrdinalIgnoreCase)))
        {
            Warn("该 GoogleSheet ID 的配置已存在");
            return;
        }

        CommitGridEdits();
        CollectGridValuesToConfig();
        SyncActiveProfile();
        var profile = new SheetProfile { ReleaseNoteId = id, Alias = alias, IosConfig = new IosConfig() };
        _profiles.Add(profile);
        _activeProfile = profile;
        _activeSheetId = id;
        _iosConfig = profile.IosConfig;
        RebuildSheetProfileCombo();
        RefreshPlanPromoDescFromConfig();
        SaveSettingsFromUi();
        Log($"[配置] 已新增 GoogleSheet 配置: {ProfileDisplayName(id, alias)}");
        _lblStatus.Text = "已新增 GoogleSheet 配置";
    }

    private void BtnEditSheetProfile_Click(object? sender, EventArgs e)
    {
        var profile = ActiveProfile();
        if (profile == null) { Warn("当前没有可修改的配置，请先点击“新增配置...”"); return; }
        if (!PromptSheetProfile(this, "编辑 GoogleSheet 配置", profile.ReleaseNoteId, profile.Alias,
                out var input, out var alias)) return;
        var id = SheetIdHelper.Extract(input);
        if (id.Length == 0) { Warn("GoogleSheet ID 不能为空"); return; }
        if (_profiles.Any(p => !ReferenceEquals(p, profile) &&
                               string.Equals(SheetIdHelper.Extract(p.ReleaseNoteId), id, StringComparison.OrdinalIgnoreCase)))
        {
            Warn("该 GoogleSheet ID 的配置已存在");
            return;
        }

        CommitGridEdits();
        CollectGridValuesToConfig();
        SyncActiveProfile();
        var oldName = ProfileDisplayName(profile.ReleaseNoteId, profile.Alias);
        profile.ReleaseNoteId = id;
        profile.Alias = alias;
        _activeSheetId = id;
        RebuildSheetProfileCombo();
        SaveSettingsFromUi();
        Log($"[配置] 已修改 GoogleSheet 配置: {oldName} -> {ProfileDisplayName(id, alias)}");
        _lblStatus.Text = "已修改 GoogleSheet 配置";
    }

    private void BtnDeleteSheetProfile_Click(object? sender, EventArgs e)
    {
        var profile = ActiveProfile();
        if (profile == null) { Warn("当前没有可删除的配置"); return; }
        var name = ProfileDisplayName(profile.ReleaseNoteId, profile.Alias);
        if (MessageBox.Show(this, $"确定删除 GoogleSheet 配置“{name}”及其保存的 Promotional Text / Description 吗？",
                "删除配置", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) != DialogResult.Yes)
            return;

        CommitGridEdits();
        CollectGridValuesToConfig();
        _profiles.Remove(profile);
        _activeProfile = _profiles.FirstOrDefault();
        _activeSheetId = _activeProfile?.ReleaseNoteId ?? "";
        RebuildSheetProfileCombo();
        RefreshPlanPromoDescFromConfig();
        SaveSettingsFromUi();
        Log($"[配置] 已删除 GoogleSheet 配置: {name}");
        _lblStatus.Text = "已删除 GoogleSheet 配置";
    }

    private static bool PromptSheetProfile(IWin32Window owner, string title, string initialId, string initialAlias,
        out string sheetId, out string alias)
    {
        sheetId = "";
        alias = "";
        using var dlg = new Form
        {
            Text = title,
            ClientSize = new Size(560, 176),
            StartPosition = FormStartPosition.CenterParent,
            FormBorderStyle = FormBorderStyle.FixedDialog,
            MinimizeBox = false,
            MaximizeBox = false,
            ShowInTaskbar = false,
        };
        var lblId = new Label { Text = "GoogleSheet ID 或链接（可粘贴 https://docs.google.com/spreadsheets/d/.../edit）：", AutoSize = true, Location = new Point(12, 12) };
        var txtId = new TextBox
        {
            Text = initialId,
            Location = new Point(12, 38),
            Width = 536,
            Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right,
        };
        var lblAlias = new Label { Text = "别名（可选，用于下拉框中区分配置）：", AutoSize = true, Location = new Point(12, 72) };
        var txtAlias = new TextBox
        {
            Text = initialAlias,
            Location = new Point(12, 98),
            Width = 536,
            Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right,
        };
        var ok = new Button
        {
            Text = "确定",
            DialogResult = DialogResult.OK,
            Width = 80,
            Location = new Point(386, 136),
            Anchor = AnchorStyles.Bottom | AnchorStyles.Right,
        };
        var cancel = new Button
        {
            Text = "取消",
            DialogResult = DialogResult.Cancel,
            Width = 80,
            Location = new Point(468, 136),
            Anchor = AnchorStyles.Bottom | AnchorStyles.Right,
        };
        dlg.Controls.AddRange(new Control[] { lblId, txtId, lblAlias, txtAlias, ok, cancel });
        dlg.AcceptButton = ok;
        dlg.CancelButton = cancel;
        dlg.Shown += (_, _) => { txtId.SelectAll(); txtId.Focus(); };
        if (dlg.ShowDialog(owner) != DialogResult.OK) return false;
        sheetId = txtId.Text.Trim();
        alias = txtAlias.Text.Trim();
        return true;
    }

    private static int CountNonEmpty(Dictionary<string, string> dict)
        => dict.Values.Count(v => !string.IsNullOrWhiteSpace(v));

    private static bool IsIosConfigEmpty(IosConfig cfg)
        => CountNonEmpty(cfg.LocalNamesIpt) == 0
           && CountNonEmpty(cfg.TitlesIpt) == 0
           && CountNonEmpty(cfg.DescriptionsIpt) == 0;

    private static bool HasPromotionalOrDescription(IosConfig cfg)
        => CountNonEmpty(cfg.TitlesIpt) > 0 || CountNonEmpty(cfg.DescriptionsIpt) > 0;

    private void UpdateIosConfigUiStatus()
    {
        if (_profiles.Count == 0)
        {
            _lblIosConfigStatus.Text = "尚未创建 GoogleSheet 配置，请点击“新增配置...”";
            _lblIosConfigStatus.ForeColor = Color.Firebrick;
        }
        else if (!HasPromotionalOrDescription(_iosConfig))
        {
            _lblIosConfigStatus.Text = $"当前配置 {ActiveProfileDisplayName()} 尚无 Promotional Text / Description，可在“iOS 本地化预览”页签编辑并保存";
            _lblIosConfigStatus.ForeColor = Color.Firebrick;
        }
        else
        {
            _lblIosConfigStatus.Text = $"当前配置 {ActiveProfileDisplayName()}：语言映射 {CountNonEmpty(_iosConfig.LocalNamesIpt)}，Promotional 标题 {CountNonEmpty(_iosConfig.TitlesIpt)}，Description {CountNonEmpty(_iosConfig.DescriptionsIpt)}（在“iOS 本地化预览”编辑并自动保存）";
            _lblIosConfigStatus.ForeColor = Color.Green;
        }
        var help = (_iosConfig.Help ?? "").Trim();
        if (help.Length > 0)
            _lblHelp.Text = help.Replace("<br>", "\r\n").Replace("<br/>", "\r\n").Replace("<br />", "\r\n");
        else if (IsIosConfigEmpty(_iosConfig))
            _lblHelp.Text = "点击“使用说明”查看网页版操作步骤。";
    }

    private ReleaseNoteConfig? BuildRuntimeConfig(out string? error, bool requireGoogle = true, bool requireIosConfig = false)
    {
        error = null;
        var activeProfile = ActiveProfile();
        var sheetId = SheetIdHelper.Extract(activeProfile?.ReleaseNoteId ?? "");
        var clientId = _txtGoogleClientId.Text.Trim();
        var clientSecret = _txtGoogleClientSecret.Text.Trim();
        var refreshToken = _txtGoogleRefreshToken.Text.Trim();
        bool useOAuth = clientId.Length > 0 && clientSecret.Length > 0 && refreshToken.Length > 0;
        bool anyOAuth = clientId.Length > 0 || clientSecret.Length > 0 || refreshToken.Length > 0;
        if (requireGoogle)
        {
            if (sheetId.Length == 0)
            {
                error = activeProfile == null
                    ? "请在“配置”页签点击“新增配置...”创建 GoogleSheet 配置"
                    : "当前 GoogleSheet 配置未设置 GoogleSheet ID，请在“配置”页签点击“编辑配置...”填写";
                return null;
            }
            if (!useOAuth)
            {
                error = anyOAuth
                    ? "Google OAuth 用户凭据不完整，请填写 client_id、client_secret、refresh_token（或点击“从 Google 凭据 JSON 导入...”）"
                    : "请在“配置”页签填写 Google OAuth 用户凭据 (client_id / client_secret / refresh_token)，或点击“从 Google 凭据 JSON 导入...”";
                return null;
            }
        }
        if (requireIosConfig && !HasPromotionalOrDescription(_iosConfig))
        {
            error = "请先在“iOS 本地化预览”页签编辑当前 GoogleSheet 配置的 Promotional Text / Description（修改后自动保存到本地）";
            return null;
        }
        var auth = new GoogleOAuthCredential
        {
            Type = "authorized_user",
            ClientId = clientId,
            ClientSecret = clientSecret,
            RefreshToken = refreshToken,
            TokenUri = GoogleFixed.TokenUri,
        };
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

        var topBar = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, ColumnCount = 2 };
        topBar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        topBar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        _btnSaveIosConfig.Text = "保存文案配置";
        _btnSaveIosConfig.AutoSize = true;
        _btnSaveIosConfig.Click += (_, _) =>
        {
            CommitGridEdits();
            CollectGridValuesToConfig();
            if (_settingsLoadFailed)
            {
                Warn("settings.json 读取/解密失败，请先在“配置”页签重新填写凭据并保存配置");
                return;
            }
            if (ActiveProfile() == null)
            {
                Warn("请先在“配置”页签点击“新增配置...”创建 GoogleSheet 配置");
                return;
            }
            SyncActiveProfile();
            SaveSettingsFromUi();
            UpdateIosConfigUiStatus();
            var promoCount = CountNonEmpty(_iosConfig.TitlesIpt);
            var descCount = CountNonEmpty(_iosConfig.DescriptionsIpt);
            Log($"[编辑] 已保存当前 GoogleSheet 配置 {ActiveProfileDisplayName()} 的 Promotional Text / Description 到 {_settingsPath}（Promotional {promoCount}，Description {descCount}）");
            _lblStatus.Text = "文案配置已保存";
            MessageBox.Show(this, $"当前 GoogleSheet 配置的 Promotional Text / Description 已保存。\r\nPromotional 非空 {promoCount}，Description 非空 {descCount}", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
        };
        topBar.Controls.Add(_btnSaveIosConfig, 0, 0);
        var hint = new Label
        {
            AutoSize = true,
            ForeColor = Color.DarkBlue,
            Text = "双击单元格或按 F2 编辑 Promotional Text / Description / What's New（多行编辑时 Ctrl+Enter 插入换行；Promotional Text 和 Description 修改后自动保存到当前 GoogleSheet 配置，What's New 与上传/生成脚本会使用修改后的内容）",
            Margin = new Padding(8, 7, 0, 6),
        };
        topBar.Controls.Add(hint, 1, 0);
        pageLayout.Controls.Add(topBar, 0, 0);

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
        bool persist = false;
        switch (e.ColumnIndex)
        {
            case 3:
                row.PromotionalText = value;
                if (!string.IsNullOrWhiteSpace(row.Language))
                {
                    SetConfigText(_iosConfig.TitlesIpt, row.Language, value);
                    persist = true;
                }
                break;
            case 4:
                row.Description = value;
                if (!string.IsNullOrWhiteSpace(row.Language))
                {
                    SetConfigText(_iosConfig.DescriptionsIpt, row.Language, value);
                    persist = true;
                }
                break;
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
        if (persist)
        {
            var fieldName = e.ColumnIndex == 3 ? "Promotional Text" : "Description";
            if (_settingsLoadFailed)
            {
                Log($"[编辑] settings.json 读取/解密失败，{row.Language} 的 {fieldName} 暂未保存到本地；请先在“配置”页签重新填写凭据并保存配置");
            }
            else if (ActiveProfile() == null)
            {
                Log($"[编辑] 当前没有 GoogleSheet 配置，{row.Language} 的 {fieldName} 暂未保存到本地；请先在“配置”页签点击“新增配置...”");
                _lblStatus.Text = "请先在“配置”页签新增 GoogleSheet 配置";
            }
            else
            {
                SaveSettingsFromUi();
                UpdateIosConfigUiStatus();
                Log($"[编辑] 已将 {row.Language} 的 {fieldName} 保存到当前 GoogleSheet 配置 ({_settingsPath})");
            }
        }
    }

    private static string NormalizeLf(string? text)
        => (text ?? "").Replace("\r\n", "\n").Replace('\r', '\n');

    private static void SetConfigText(Dictionary<string, string> dict, string language, string value)
    {
        if (string.IsNullOrWhiteSpace(language)) return;
        if (string.IsNullOrWhiteSpace(value)) dict.Remove(language);
        else dict[language] = value;
    }

    /// <summary>
    /// 把预览表格中当前显示的 Promotional Text / Description 同步进当前配置，
    /// 避免个别情况下单元格编辑未触发 CellEndEdit 时保存不到本地。
    /// 返回是否修改了配置。
    /// </summary>
    private bool CollectGridValuesToConfig()
    {
        if (_dgvLocales.Rows.Count == 0) return false;
        bool configChanged = false;
        foreach (DataGridViewRow gridRow in _dgvLocales.Rows)
        {
            if (gridRow.Tag is not PlanRow row || gridRow.Cells.Count <= 5) continue;
            var promo = NormalizeLf(gridRow.Cells[3].Value?.ToString() ?? "");
            var desc = NormalizeLf(gridRow.Cells[4].Value?.ToString() ?? "");
            var whatsNew = NormalizeLf(gridRow.Cells[5].Value?.ToString() ?? "");
            if (string.Equals(row.PromotionalText, promo, StringComparison.Ordinal) &&
                string.Equals(row.Description, desc, StringComparison.Ordinal) &&
                string.Equals(row.WhatsNew, whatsNew, StringComparison.Ordinal))
                continue;

            var promoChanged = !string.Equals(row.PromotionalText, promo, StringComparison.Ordinal);
            var descChanged = !string.Equals(row.Description, desc, StringComparison.Ordinal);
            row.PromotionalText = promo;
            row.Description = desc;
            row.WhatsNew = whatsNew;
            if (!string.IsNullOrWhiteSpace(row.Language))
            {
                if (promoChanged)
                {
                    SetConfigText(_iosConfig.TitlesIpt, row.Language, promo);
                    configChanged = true;
                }
                if (descChanged)
                {
                    SetConfigText(_iosConfig.DescriptionsIpt, row.Language, desc);
                    configChanged = true;
                }
            }
            _edits[row.Locale] = new LocaleTexts
            {
                PromotionalText = row.PromotionalText,
                Description = row.Description,
                WhatsNew = row.WhatsNew,
            };
        }
        return configChanged;
    }

    /// <summary>切换 GoogleSheet 配置后，用当前配置的 Promotional Text / Description 刷新预览表，保留 What's New 编辑。</summary>
    private void RefreshPlanPromoDescFromConfig()
    {
        if (_plan.Count == 0) return;
        var newEdits = new Dictionary<string, LocaleTexts>();
        foreach (var row in _plan)
        {
            var promo = IosConfig.DecodeConfigText(_iosConfig.TitlesIpt.GetValueOrDefault(row.Language));
            var desc = IosConfig.DecodeConfigText(_iosConfig.DescriptionsIpt.GetValueOrDefault(row.Language));
            row.PromotionalText = promo;
            row.Description = desc;
            if (row.Valid)
            {
                var missing = new List<string>();
                if (promo.Length == 0) missing.Add("PromotionalText");
                if (desc.Length == 0) missing.Add("Description");
                row.Status = missing.Count == 0 ? "可上传" : $"可上传(缺少{string.Join("/", missing)})";
            }
            if (_localeNotes.TryGetValue(row.Language, out var originalWhatsNew) &&
                !string.Equals(row.WhatsNew, originalWhatsNew, StringComparison.Ordinal))
            {
                newEdits[row.Locale] = new LocaleTexts
                {
                    PromotionalText = promo,
                    Description = desc,
                    WhatsNew = row.WhatsNew,
                };
            }
        }
        _edits.Clear();
        foreach (var kv in newEdits) _edits[kv.Key] = kv.Value;
        BindPlanGrid();
    }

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

        _chkScriptUpdateAll.Text = "同时更新 Promotional Text 和 Description（与上传页一致；取消勾选则只更新 What's New）";
        _chkScriptUpdateAll.Checked = true;
        _chkScriptUpdateAll.AutoSize = true;
        _chkScriptUpdateAll.Margin = new Padding(12, 6, 0, 0);
        bar.Controls.Add(_chkScriptUpdateAll);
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
                _profiles = s.SheetProfiles ?? new List<SheetProfile>();
                foreach (var p in _profiles) p.IosConfig ??= new IosConfig();
                _activeSheetId = s.ActiveSheetId ?? "";
                _activeProfile = _profiles.FirstOrDefault(p =>
                    string.Equals(SheetIdHelper.Extract(p.ReleaseNoteId), SheetIdHelper.Extract(_activeSheetId), StringComparison.OrdinalIgnoreCase))
                    ?? _profiles.FirstOrDefault();
                if (_activeProfile != null) _activeSheetId = _activeProfile.ReleaseNoteId;

                _txtGoogleClientId.Text = s.GoogleClientId ?? "";
                _txtGoogleClientSecret.Text = s.GoogleClientSecret ?? "";
                _txtGoogleRefreshToken.Text = s.GoogleRefreshToken ?? "";

                _txtIssuerId.Text = s.IssuerId;
                _txtKeyId.Text = s.KeyId;
                _txtKeyPath.Text = s.PrivateKeyPath;
                _txtAppId.Text = s.AppId;
                _txtBundleId.Text = s.BundleId;
                _txtVersionId.Text = s.AppStoreVersionId;
                _txtScriptVersionId.Text = s.AppStoreVersionId;
                _txtVersion.Text = s.LastVersion;

                _chkAutoUpdate.Checked = s.AutoCheckUpdate;
                _skippedUpdateVersion = s.SkippedUpdateVersion ?? "";
            }
        }
        catch (Exception ex)
        {
            _settingsLoadFailed = true;
            Log("读取 settings.json 失败: " + ex.Message);
            Log("原 settings.json 未被修改；请重新填写凭据并点击“保存配置”（或关闭程序后重新打开会再次尝试）。");
        }

        RebuildSheetProfileCombo();
        UpdateGoogleAuthUiStatus();
    }

    private void SaveSettingsFromUi()
    {
        try
        {
            CollectGridValuesToConfig();
            SyncActiveProfile();
            var s = new AscSettings
            {
                SheetProfiles = _profiles,
                ActiveSheetId = _activeSheetId,
                GoogleClientId = _txtGoogleClientId.Text.Trim(),
                GoogleClientSecret = _txtGoogleClientSecret.Text.Trim(),
                GoogleRefreshToken = _txtGoogleRefreshToken.Text.Trim(),

                IssuerId = _txtIssuerId.Text.Trim(),
                KeyId = _txtKeyId.Text.Trim(),
                PrivateKeyPath = _txtKeyPath.Text.Trim(),
                AppId = _txtAppId.Text.Trim(),
                BundleId = _txtBundleId.Text.Trim(),
                AppStoreVersionId = _txtVersionId.Text.Trim(),
                LastVersion = _txtVersion.Text.Trim(),

                AutoCheckUpdate = _chkAutoUpdate.Checked,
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

        // AppleStoreStrings 工作表的 Promotional Text / Description → 填入当前配置（按 iOS 语言标签），
        // Release Notes 工作表的版本内容 → What's New（_localeNotes）。
        var sheetPromos = parsed.BuildLocalePromotionalTexts();
        var sheetDescs = parsed.BuildLocaleDescriptions();
        if (sheetPromos.Count > 0 || sheetDescs.Count > 0)
        {
            foreach (var kv in sheetPromos) SetConfigText(_iosConfig.TitlesIpt, kv.Key, kv.Value);
            foreach (var kv in sheetDescs) SetConfigText(_iosConfig.DescriptionsIpt, kv.Key, kv.Value);
            SyncActiveProfile();
            UpdateIosConfigUiStatus();
            Log($"[解析] 已从 \"{ReleaseNoteParser.AppleStoreStringsSheet}\" 读取 Promotional Text（{sheetPromos.Count} 个 iOS 语言标签）和 Description（{sheetDescs.Count} 个 iOS 语言标签），填入当前 GoogleSheet 配置 {ActiveProfileDisplayName()} 的 iOS 本地化预览");
        }
        else
        {
            Log($"[解析] \"{ReleaseNoteParser.AppleStoreStringsSheet}\" 中没有可用的 Promotional Text / Description，iOS 本地化预览使用本地已保存文案");
        }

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
            // 语言种类以 GoogleSheet Release Notes 为准：App Store 中多余的本地化不显示、不上传。
            if (!cfg.IosConfig.TryResolveReleaseNoteLanguage(loc.Locale, _localeNotes, out var language))
                continue;

            var row = new PlanRow
            {
                LocalizationId = loc.Id,
                Locale = loc.Locale,
                Language = language,
            };
            if (!_localeNotes.TryGetValue(language, out var whatsNew))
            {
                row.Status = $"缺少 ReleaseNote ({language})";
                row.Valid = false;
            }
            else
            {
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
            if (!AppStoreConnectClient.VersionMatches(info.VersionString, version))
            {
                throw new InvalidOperationException($"版本号不匹配: App Store 为 {info.VersionString}，当前填写 {version.Trim()}");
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

        var result = ScriptGenerator.Generate(dataJson, version, _notes, cfg.IosConfig, _edits, _chkScriptUpdateAll.Checked);
        if (result.Errors.Count > 0)
        {
            _txtScript.Text = "生成失败:\r\n" + ToCrLf(string.Join("\r\n", result.Errors));
            Log("[脚本] 生成失败: " + string.Join("; ", result.Errors));
            Warn(string.Join("\r\n", result.Errors));
            return;
        }
        _txtScript.Text = ToCrLf(result.Script);
        Log($"[脚本] 已生成版本 {result.ReleaseVersion} ReleaseNote 脚本 ({result.Script.Length} 字符)，更新内容: {(_chkScriptUpdateAll.Checked ? "Promotional Text + Description + What's New" : "仅 What's New")}");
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
        var url = UpdateService.DefaultSource;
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
        var url = UpdateService.DefaultSource;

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
                OpenLocation(string.IsNullOrWhiteSpace(info.RepositoryUrl) ? info.Url : info.RepositoryUrl);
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