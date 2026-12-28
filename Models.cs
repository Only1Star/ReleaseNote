using System.Text.Json.Serialization;

namespace ReleaseNoteTool;

/// <summary>Google OAuth 用户凭据（authorized_user，使用 refresh_token 换取访问令牌）。</summary>
public class GoogleOAuthCredential
{
    [JsonPropertyName("type")]
    public string Type { get; set; } = "authorized_user";

    [JsonPropertyName("client_id")]
    public string ClientId { get; set; } = "";

    [JsonPropertyName("client_secret")]
    public string ClientSecret { get; set; } = "";

    [JsonPropertyName("refresh_token")]
    public string RefreshToken { get; set; } = "";

    [JsonPropertyName("token_uri")]
    public string TokenUri { get; set; } = GoogleFixed.TokenUri;

    [JsonIgnore]
    public bool HasAuthorizedUserCredentials =>
        !string.IsNullOrWhiteSpace(ClientId) &&
        !string.IsNullOrWhiteSpace(ClientSecret) &&
        !string.IsNullOrWhiteSpace(RefreshToken);
}

public class IosConfig
{
    [JsonPropertyName("help")]
    public string Help { get; set; } = "";

    [JsonPropertyName("localNamesIpt")]
    public Dictionary<string, string> LocalNamesIpt { get; set; } = new();

    [JsonPropertyName("titlesIpt")]
    public Dictionary<string, string> TitlesIpt { get; set; } = new();

    [JsonPropertyName("descriptionsIpt")]
    public Dictionary<string, string> DescriptionsIpt { get; set; } = new();

    /// <summary>
    /// 内置的 App Store locale → Release Notes 语言标签默认映射。
    /// 当 iosConfig.localNamesIpt 缺失或不包含某个 locale 时作为回退，避免只导入 titlesIpt/descriptionsIpt 时无法映射。
    /// </summary>
    public static readonly IReadOnlyDictionary<string, string> DefaultLocalNamesIpt = new Dictionary<string, string>
    {
        ["ar-SA"] = "en-US",
        ["ca"] = "ca",
        ["cs"] = "cs-CZ",
        ["da"] = "da-DK",
        ["de-DE"] = "de-DE",
        ["el"] = "el-GR",
        ["en-AU"] = "en-AU",
        ["en-CA"] = "en-CA",
        ["en-GB"] = "en-GB",
        ["en-US"] = "en-US",
        ["es-ES"] = "es-ES",
        ["es-MX"] = "es-ES",
        ["fi"] = "fi-FI",
        ["fr-CA"] = "fr-CA",
        ["fr-FR"] = "fr-FR",
        ["he"] = "en-US",
        ["hi"] = "en-US",
        ["hr"] = "hr",
        ["hu"] = "hu-HU",
        ["id"] = "id",
        ["it"] = "it-IT",
        ["ja"] = "ja-JP",
        ["ko"] = "ko-KR",
        ["ms"] = "en-US",
        ["nl-NL"] = "nl-NL",
        ["no"] = "en-US",
        ["pl"] = "pl-PL",
        ["pt-BR"] = "pt-BR",
        ["pt-PT"] = "pt-PT",
        ["ro"] = "ro",
        ["ru"] = "ru-RU",
        ["sk"] = "sk",
        ["sv"] = "sv-SE",
        ["th"] = "th",
        ["tr"] = "tr-TR",
        ["uk"] = "en-US",
        ["vi"] = "en-US",
        ["zh-Hans"] = "zh-CN",
        ["zh-Hant"] = "zh-TW",
    };

    /// <summary>把 App Store locale 解析为 Release Notes 语言标签：优先 localNamesIpt，其次内置默认映射，最后按相同标签回退。</summary>
    public string ResolveLanguage(string locale)
    {
        if (LocalNamesIpt.TryGetValue(locale, out var mapped) && !string.IsNullOrWhiteSpace(mapped))
            return mapped;
        if (DefaultLocalNamesIpt.TryGetValue(locale, out mapped))
            return mapped;
        return locale;
    }

    /// <summary>
    /// 按 GoogleSheet Release Notes 实际包含的语言（localeNotes 的键）解析 App Store locale。
    /// 只有解析结果存在于 localeNotes 且语种主代码与 locale 一致时才视为需要处理的本地化；
    /// 例如 zh-Hans→zh-CN、es-MX→es-ES、cs→cs-CZ 允许，
    /// 而 ar-SA/he/hi/ms/no/uk/vi 等回退到 en-US 的 App Store 额外语言返回 false（不显示、不上传、不生成脚本）。
    /// </summary>
    public bool TryResolveReleaseNoteLanguage(string locale, IReadOnlyDictionary<string, string> localeNotes, out string language)
    {
        language = "";
        var loc = (locale ?? "").Trim();
        if (loc.Length == 0 || localeNotes == null || localeNotes.Count == 0) return false;

        var mapped = ResolveLanguage(loc);
        if (string.IsNullOrWhiteSpace(mapped) || !localeNotes.ContainsKey(mapped)) return false;
        if (!SamePrimaryLanguage(loc, mapped)) return false;

        language = mapped;
        return true;
    }

    private static bool SamePrimaryLanguage(string a, string b)
    {
        static string Primary(string tag)
        {
            var s = (tag ?? "").Trim();
            int sep = s.IndexOfAny(new[] { '-', '_' });
            return (sep > 0 ? s[..sep] : s).ToLowerInvariant();
        }
        return Primary(a) == Primary(b);
    }

    /// <summary>
    /// 配置中的标题/描述使用字面量 "\n" 表示换行（与 wmtools 浏览器脚本行为一致），
    /// 调用 App Store Connect API 时需要还原成真正的换行符。
    /// </summary>
    public static string DecodeConfigText(string? text)
    {
        if (string.IsNullOrEmpty(text)) return "";
        return text.Replace("\\n", "\n").Replace("\\r", "\r");
    }
}

public class ReleaseNoteConfig
{
    [JsonPropertyName("releaseNoteId")]
    public string ReleaseNoteId { get; set; } = "";

    [JsonPropertyName("auth")]
    public GoogleOAuthCredential Auth { get; set; } = new();

    [JsonPropertyName("iosConfig")]
    public IosConfig IosConfig { get; set; } = new();

    private static readonly System.Text.Json.JsonSerializerOptions Options = new()
    {
        PropertyNameCaseInsensitive = true,
        ReadCommentHandling = System.Text.Json.JsonCommentHandling.Skip,
        AllowTrailingCommas = true,
    };

    public static ReleaseNoteConfig Load(string path)
    {
        var json = File.ReadAllText(path);
        var config = System.Text.Json.JsonSerializer.Deserialize<ReleaseNoteConfig>(json, Options)
                     ?? throw new InvalidOperationException("配置文件内容为空: " + path);
        if (string.IsNullOrWhiteSpace(config.ReleaseNoteId))
            throw new InvalidOperationException("配置缺少 releaseNoteId: " + path);
        if (!config.Auth.HasAuthorizedUserCredentials)
            throw new InvalidOperationException("配置缺少 Google authorized_user 凭据（client_id / client_secret / refresh_token）: " + path);
        return config;
    }
}

/// <summary>某个 locale 在“iOS 本地化预览”中手动修改后的完整文案。</summary>
public class LocaleTexts
{
    public string PromotionalText { get; set; } = "";
    public string Description { get; set; } = "";
    public string WhatsNew { get; set; } = "";
}

/// <summary>
/// 一套按 GoogleSheet ID 区分的本地配置，包含 iOS 本地化预览使用的 Promotional Text / Description / 语言映射。
/// </summary>
public class SheetProfile
{
    [JsonPropertyName("releaseNoteId")]
    public string ReleaseNoteId { get; set; } = "";

    /// <summary>用户自定义别名，便于在下拉框中区分多套配置。</summary>
    [JsonPropertyName("alias")]
    public string Alias { get; set; } = "";

    [JsonPropertyName("iosConfig")]
    public IosConfig IosConfig { get; set; } = new();
}

/// <summary>App Store Connect API 设置，保存在 %APPDATA%\ReleaseNoteTool\config\settings.json（Google 凭据字段由 SettingsStorage 用 DPAPI 加密落盘）。</summary>
public class AscSettings
{
    // Google 账号 / GoogleSheet 多套配置（按 GoogleSheet ID 区分）
    public List<SheetProfile> SheetProfiles { get; set; } = new();
    public string ActiveSheetId { get; set; } = "";
    // OAuth authorized_user 凭据
    public string GoogleClientId { get; set; } = "";
    public string GoogleClientSecret { get; set; } = "";
    public string GoogleRefreshToken { get; set; } = "";

    // App Store Connect API
    public string IssuerId { get; set; } = "";
    public string KeyId { get; set; } = "";
    public string PrivateKeyPath { get; set; } = "";
    public string AppId { get; set; } = "";
    public string BundleId { get; set; } = "";
    public string AppStoreVersionId { get; set; } = "";
    public string LastVersion { get; set; } = "";

    // 软件更新（固定使用 GitHub Release 模式，仓库见 UpdateService.DefaultGitHubRepo）
    public bool AutoCheckUpdate { get; set; } = true;
    public string SkippedUpdateVersion { get; set; } = "";

    /// <summary>获取当前选中的 GoogleSheet 配置；找不到时回退到第一套配置。</summary>
    public SheetProfile? GetActiveProfile()
    {
        if (SheetProfiles == null || SheetProfiles.Count == 0) return null;
        var id = SheetIdHelper.Extract(ActiveSheetId);
        if (id.Length > 0)
        {
            var matched = SheetProfiles.FirstOrDefault(p =>
                string.Equals(SheetIdHelper.Extract(p.ReleaseNoteId), id, StringComparison.OrdinalIgnoreCase));
            if (matched != null) return matched;
        }
        return SheetProfiles[0];
    }
}

/// <summary>固定的 Google URL 与 GoogleSheet ID 解析。</summary>
public static class GoogleFixed
{
    public const string TokenUri = "https://oauth2.googleapis.com/token";
    public const string DriveExportApiBase = "https://www.googleapis.com/drive/v3/files";
    public const string SheetsApiBase = "https://sheets.googleapis.com/v4/spreadsheets";
    public const string DriveScope = "https://www.googleapis.com/auth/drive";
    public const string DriveReadonlyScope = "https://www.googleapis.com/auth/drive.readonly";
    public const string DriveFileScope = "https://www.googleapis.com/auth/drive.file";
    public const string SheetsScope = "https://www.googleapis.com/auth/spreadsheets";
    public const string SheetsReadonlyScope = "https://www.googleapis.com/auth/spreadsheets.readonly";
}

public static class SheetIdHelper
{
    private static readonly System.Text.RegularExpressions.Regex PathRegex =
        new(@"/spreadsheets/d/([A-Za-z0-9_-]+)", System.Text.RegularExpressions.RegexOptions.Compiled);
    private static readonly System.Text.RegularExpressions.Regex QueryRegex =
        new(@"[?&]id=([A-Za-z0-9_-]+)", System.Text.RegularExpressions.RegexOptions.Compiled);

    /// <summary>支持直接填 GoogleSheet ID，或粘贴完整链接（自动提取 /spreadsheets/d/{id}）。</summary>
    public static string Extract(string? input)
    {
        var s = (input ?? "").Trim();
        if (s.Length == 0) return "";
        var m = PathRegex.Match(s);
        if (m.Success) return m.Groups[1].Value;
        var m2 = QueryRegex.Match(s);
        if (m2.Success) return m2.Groups[1].Value;
        return s;
    }
}