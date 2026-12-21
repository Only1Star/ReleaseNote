using System.Text.Json.Serialization;

namespace ReleaseNoteTool;

public class GoogleServiceAccount
{
    [JsonPropertyName("type")]
    public string Type { get; set; } = "service_account";

    [JsonPropertyName("project_id")]
    public string? ProjectId { get; set; }

    [JsonPropertyName("private_key_id")]
    public string? PrivateKeyId { get; set; }

    [JsonPropertyName("private_key")]
    public string PrivateKey { get; set; } = "";

    [JsonPropertyName("client_email")]
    public string ClientEmail { get; set; } = "";

    [JsonPropertyName("client_id")]
    public string? ClientId { get; set; }

    [JsonPropertyName("client_secret")]
    public string? ClientSecret { get; set; }

    [JsonPropertyName("refresh_token")]
    public string? RefreshToken { get; set; }

    [JsonPropertyName("token_uri")]
    public string TokenUri { get; set; } = "https://oauth2.googleapis.com/token";

    /// <summary>是否为 OAuth 用户凭据（authorized_user，使用 refresh_token 换取访问令牌）。</summary>
    [JsonIgnore]
    public bool IsAuthorizedUser =>
        string.Equals(Type, "authorized_user", StringComparison.OrdinalIgnoreCase) ||
        (!string.IsNullOrWhiteSpace(RefreshToken) &&
         !string.IsNullOrWhiteSpace(ClientId) &&
         !string.IsNullOrWhiteSpace(ClientSecret));

    [JsonIgnore]
    public bool HasAuthorizedUserCredentials =>
        !string.IsNullOrWhiteSpace(ClientId) &&
        !string.IsNullOrWhiteSpace(ClientSecret) &&
        !string.IsNullOrWhiteSpace(RefreshToken);

    [JsonIgnore]
    public bool HasServiceAccountCredentials =>
        !string.IsNullOrWhiteSpace(ClientEmail) &&
        !string.IsNullOrWhiteSpace(PrivateKey);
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
    public GoogleServiceAccount Auth { get; set; } = new();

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
        if (config.Auth.IsAuthorizedUser)
        {
            if (!config.Auth.HasAuthorizedUserCredentials)
                throw new InvalidOperationException("配置缺少 Google authorized_user 凭据（client_id / client_secret / refresh_token）: " + path);
        }
        else if (!config.Auth.HasServiceAccountCredentials)
        {
            throw new InvalidOperationException("配置缺少 Google 服务账号 auth 信息 (client_email / private_key): " + path);
        }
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

/// <summary>App Store Connect API 设置，保存在 %APPDATA%\ReleaseNoteTool\config\settings.json（Google 凭据字段由 SettingsStorage 用 DPAPI 加密落盘）。</summary>
public class AscSettings
{
    // Google 账号 / GoogleSheet
    public string ReleaseNoteId { get; set; } = "";
    public string GoogleClientEmail { get; set; } = "";
    public string GooglePrivateKey { get; set; } = "";
    // OAuth authorized_user 凭据（与上面的服务账号二选一；两者都完整时优先使用 OAuth 用户凭据）
    public string GoogleClientId { get; set; } = "";
    public string GoogleClientSecret { get; set; } = "";
    public string GoogleRefreshToken { get; set; } = "";
    public IosConfig IosConfig { get; set; } = new();

    // App Store Connect API
    public string IssuerId { get; set; } = "";
    public string KeyId { get; set; } = "";
    public string PrivateKeyPath { get; set; } = "";
    public string AppId { get; set; } = "";
    public string BundleId { get; set; } = "";
    public string AppStoreVersionId { get; set; } = "";
    public string LastVersion { get; set; } = "";

    // 软件更新
    public bool AutoCheckUpdate { get; set; } = true;
    public string UpdateManifestUrl { get; set; } = "";
    public string SkippedUpdateVersion { get; set; } = "";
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