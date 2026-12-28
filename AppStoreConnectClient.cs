using System.Net.Http.Headers;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;

namespace ReleaseNoteTool;

public class AppStoreLocalization
{
    public string Id { get; set; } = "";
    public string Locale { get; set; } = "";
}

public class AppStoreVersionInfo
{
    public string Id { get; set; } = "";
    public string VersionString { get; set; } = "";
    public string State { get; set; } = "";
    public string? CreatedDate { get; set; }
    public List<AppStoreLocalization> Localizations { get; } = new();
}

public class LocalizationPatch
{
    public string LocalizationId { get; set; } = "";
    public string Locale { get; set; } = "";
    public string Language { get; set; } = "";
    public string? PromotionalText { get; set; }
    public string? Description { get; set; }
    public string? WhatsNew { get; set; }
}

/// <summary>App Store Connect 官方 API 客户端（ES256 JWT 鉴权）。</summary>
public class AppStoreConnectClient
{
    private const string BaseUrl = "https://api.appstoreconnect.apple.com";
    private static readonly HttpClient Http = new() { Timeout = TimeSpan.FromMinutes(2) };

    private readonly AscSettings _settings;
    private readonly string _issuerId;
    private readonly string _keyId;
    private readonly string _privateKeyPem;

    public AppStoreConnectClient(AscSettings settings)
    {
        _settings = settings;
        if (string.IsNullOrWhiteSpace(settings.IssuerId)) throw new InvalidOperationException("请填写 App Store Connect API 的 Issuer ID");
        if (string.IsNullOrWhiteSpace(settings.KeyId)) throw new InvalidOperationException("请填写 App Store Connect API 的 Key ID");
        if (string.IsNullOrWhiteSpace(settings.PrivateKeyPath) || !File.Exists(settings.PrivateKeyPath))
            throw new InvalidOperationException("找不到 App Store Connect API 私钥文件(.p8): " + settings.PrivateKeyPath);
        _issuerId = settings.IssuerId.Trim();
        _keyId = settings.KeyId.Trim();
        _privateKeyPem = File.ReadAllText(settings.PrivateKeyPath);
    }

    private string CreateToken()
    {
        var now = DateTimeOffset.UtcNow.ToUnixTimeSeconds();
        var header = JsonSerializer.Serialize(new Dictionary<string, object>
        {
            ["alg"] = "ES256",
            ["kid"] = _keyId,
            ["typ"] = "JWT",
        });
        var payload = JsonSerializer.Serialize(new Dictionary<string, object>
        {
            ["iss"] = _issuerId,
            ["iat"] = now,
            ["exp"] = now + 900,
            ["aud"] = "appstoreconnect-v1",
        });
        var signingInput = GoogleDriveClient.Base64UrlEncode(Encoding.UTF8.GetBytes(header)) + "." +
                          GoogleDriveClient.Base64UrlEncode(Encoding.UTF8.GetBytes(payload));

        using var ecdsa = ECDsa.Create();
        ecdsa.ImportFromPem(_privateKeyPem);
        var signature = ecdsa.SignData(Encoding.UTF8.GetBytes(signingInput), HashAlgorithmName.SHA256,
            DSASignatureFormat.IeeeP1363FixedFieldConcatenation);
        return signingInput + "." + GoogleDriveClient.Base64UrlEncode(signature);
    }

    private async Task<JsonDocument> SendAsync(HttpMethod method, string relativeUrl, string? jsonBody, CancellationToken ct)
    {
        using var req = new HttpRequestMessage(method, BaseUrl + relativeUrl);
        req.Headers.Authorization = new AuthenticationHeaderValue("Bearer", CreateToken());
        req.Headers.Accept.Add(new MediaTypeWithQualityHeaderValue("application/json"));
        if (jsonBody != null)
        {
            req.Content = new StringContent(jsonBody, Encoding.UTF8);
            req.Content.Headers.ContentType = new MediaTypeHeaderValue("application/json");
            req.Content.Headers.ContentType.CharSet = null;
        }
        var resp = await Http.SendAsync(req, ct);
        var body = await resp.Content.ReadAsStringAsync(ct);
        if (!resp.IsSuccessStatusCode)
        {
            throw new InvalidOperationException(
                $"App Store Connect API 请求失败: {method} {relativeUrl}\nHTTP {(int)resp.StatusCode} {resp.ReasonPhrase}\n{SummarizeError(body)}");
        }
        try
        {
            return JsonDocument.Parse(body);
        }
        catch (JsonException)
        {
            throw new InvalidOperationException($"App Store Connect API 返回了非 JSON 内容:\n{Truncate(body, 1000)}");
        }
    }

    public async Task<string> ResolveAppIdAsync(CancellationToken ct = default)
    {
        if (!string.IsNullOrWhiteSpace(_settings.AppId)) return _settings.AppId.Trim();
        var bundleId = _settings.BundleId.Trim();
        if (bundleId.Length == 0)
            throw new InvalidOperationException("请填写 App ID 或 Bundle ID");

        using var doc = await SendAsync(HttpMethod.Get,
            $"/v1/apps?filter%5BbundleId%5D={Uri.EscapeDataString(bundleId)}&limit=1", null, ct);
        var data = doc.RootElement.GetProperty("data");
        if (data.ValueKind != JsonValueKind.Array || data.GetArrayLength() == 0)
            throw new InvalidOperationException($"未找到 Bundle ID 为 {bundleId} 的 App");
        return data[0].GetProperty("id").GetString()!;
    }

    /// <summary>通过 App ID / Bundle ID + 版本号 查找 App Store 版本及其本地化信息。</summary>
    public async Task<AppStoreVersionInfo> FindVersionAsync(string version, CancellationToken ct = default)
    {
        version = version.Trim();
        var appId = await ResolveAppIdAsync(ct);
        var all = new List<AppStoreVersionInfo>();
        string? nextUrl = $"/v1/apps/{Uri.EscapeDataString(appId)}/appStoreVersions?filter%5Bplatform%5D=IOS&limit=200&include=appStoreVersionLocalizations&limit%5BappStoreVersionLocalizations%5D=100";
        while (!string.IsNullOrEmpty(nextUrl))
        {
            using var doc = await SendAsync(HttpMethod.Get, nextUrl, null, ct);
            ParseVersionsResponse(doc.RootElement, all, out nextUrl);
        }

        var exact = all.Where(v => string.Equals(v.VersionString, version, StringComparison.Ordinal))
            .OrderByDescending(v => v.CreatedDate ?? "", StringComparer.Ordinal).ToList();
        if (exact.Count > 0)
        {
            var chosen = Preferred(exact);
            chosen.State = chosen.State + (exact.Count > 1 ? $" (匹配到{exact.Count}个版本，已选最新)" : "");
            return chosen;
        }

        var normalized = all.Where(v => VersionMatches(v.VersionString, version))
            .OrderByDescending(v => v.CreatedDate ?? "", StringComparer.Ordinal).ToList();
        if (normalized.Count > 0) return Preferred(normalized);

        throw new InvalidOperationException(
            $"App 下没有找到版本 {version}。可用版本: {string.Join(", ", all.Select(v => $"{v.VersionString}[{v.State}]").Take(30))}");
    }

    private static AppStoreVersionInfo Preferred(List<AppStoreVersionInfo> list)
    {
        // 优先选择可编辑状态的版本，其次取最新创建
        var editable = list.Where(v => IsEditableState(v.State)).OrderByDescending(v => v.CreatedDate ?? "", StringComparer.Ordinal).FirstOrDefault();
        return editable ?? list[0];
    }

    private static bool IsEditableState(string state)
        => state.Contains("PREPARE_FOR_SUBMISSION", StringComparison.OrdinalIgnoreCase)
           || state.Contains("METADATA_REJECTED", StringComparison.OrdinalIgnoreCase)
           || state.Contains("REJECTED", StringComparison.OrdinalIgnoreCase)
           || state.Contains("DEVELOPER_REJECTED", StringComparison.OrdinalIgnoreCase);

    /// <summary>通过 AppStoreVersions ID 直接查询（与 Vue 页面填写 AppStoreVersions 的流程对应）。</summary>
    public async Task<AppStoreVersionInfo> GetVersionByIdAsync(string versionId, CancellationToken ct = default)
    {
        using var doc = await SendAsync(HttpMethod.Get,
            $"/v1/appStoreVersions/{Uri.EscapeDataString(versionId)}?include=appStoreVersionLocalizations&limit%5BappStoreVersionLocalizations%5D=100",
            null, ct);
        var list = new List<AppStoreVersionInfo>();
        ParseVersionsResponse(doc.RootElement, list, out _);
        if (list.Count == 0) throw new InvalidOperationException("API 未返回版本信息");
        return list[0];
    }

    private static void ParseVersionsResponse(JsonElement root, List<AppStoreVersionInfo> output, out string? nextUrl)
    {
        nextUrl = null;
        if (root.TryGetProperty("links", out var links) && links.TryGetProperty("next", out var nextEl))
        {
            var next = nextEl.GetString();
            if (!string.IsNullOrEmpty(next))
            {
                if (next.StartsWith(BaseUrl, StringComparison.OrdinalIgnoreCase)) nextUrl = next[BaseUrl.Length..];
                else if (next.StartsWith("http", StringComparison.OrdinalIgnoreCase)) nextUrl = null; // 仅支持 api.appstoreconnect.apple.com
                else nextUrl = next;
            }
        }

        // included: 本地化信息
        var localizations = new Dictionary<string, List<AppStoreLocalization>>();
        if (root.TryGetProperty("included", out var included) && included.ValueKind == JsonValueKind.Array)
        {
            foreach (var item in included.EnumerateArray())
            {
                var type = item.TryGetProperty("type", out var t) ? t.GetString() : null;
                if (type != "appStoreVersionLocalizations") continue;
                var locId = item.GetProperty("id").GetString() ?? "";
                var locale = item.TryGetProperty("attributes", out var attrs) && attrs.TryGetProperty("locale", out var l)
                    ? l.GetString() ?? ""
                    : "";
                if (locId.Length == 0) continue;
                localizations[locId] = new List<AppStoreLocalization> { new() { Id = locId, Locale = locale } };
            }
        }

        void AddVersion(JsonElement v)
        {
            var info = new AppStoreVersionInfo
            {
                Id = v.GetProperty("id").GetString() ?? "",
                VersionString = v.TryGetProperty("attributes", out var attrs) && attrs.TryGetProperty("versionString", out var vs) ? vs.GetString() ?? "" : "",
                State = v.TryGetProperty("attributes", out var attrs2)
                    ? (attrs2.TryGetProperty("appStoreState", out var st1) ? st1.GetString()
                       : attrs2.TryGetProperty("state", out var st2) ? st2.GetString() : "") ?? ""
                    : "",
                CreatedDate = v.TryGetProperty("attributes", out var attrs3) && attrs3.TryGetProperty("createdDate", out var cd) ? cd.GetString() : null,
            };

            // relationships.appStoreVersionLocalizations.data
            if (v.TryGetProperty("relationships", out var rels) &&
                rels.TryGetProperty("appStoreVersionLocalizations", out var rel) &&
                rel.GetProperty("data").ValueKind == JsonValueKind.Array)
            {
                foreach (var locRef in rel.GetProperty("data").EnumerateArray())
                {
                    var locId = locRef.TryGetProperty("id", out var idEl) ? idEl.GetString() ?? "" : "";
                    if (locId.Length == 0) continue;
                    if (localizations.TryGetValue(locId, out var found))
                        info.Localizations.Add(new AppStoreLocalization { Id = found[0].Id, Locale = found[0].Locale });
                    else
                        info.Localizations.Add(new AppStoreLocalization { Id = locId, Locale = "" });
                }
            }
            output.Add(info);
        }

        if (!root.TryGetProperty("data", out var data)) return;
        if (data.ValueKind == JsonValueKind.Array)
        {
            foreach (var v in data.EnumerateArray()) AddVersion(v);
        }
        else if (data.ValueKind == JsonValueKind.Object)
        {
            AddVersion(data);
        }
    }

    public static string NormalizeVersionForCompare(string versionString)
    {
        var idx = versionString.LastIndexOf('.');
        return idx > 0 ? versionString[..idx] : versionString;
    }

    /// <summary>
    /// 判断 App Store 的 versionString 与界面填写的版本号是否匹配：
    /// 支持完全相同（1.2.0 == 1.2.0）、去掉最后一段（App Store 1.2.0 == 填写 1.2），
    /// 以及忽略末尾 .0（1.2.0 == 1.2）。
    /// </summary>
    public static bool VersionMatches(string appStoreVersionString, string version)
    {
        var a = (appStoreVersionString ?? "").Trim();
        var v = (version ?? "").Trim();
        if (a.Length == 0 || v.Length == 0) return false;
        if (string.Equals(a, v, StringComparison.OrdinalIgnoreCase)) return true;
        if (string.Equals(NormalizeVersionForCompare(a), v, StringComparison.OrdinalIgnoreCase)) return true;
        if (string.Equals(a, NormalizeVersionForCompare(v), StringComparison.OrdinalIgnoreCase)) return true;
        return string.Equals(TrimTrailingZeroSegments(a), TrimTrailingZeroSegments(v), StringComparison.OrdinalIgnoreCase);
    }

    private static string TrimTrailingZeroSegments(string version)
    {
        var parts = version.Split('.').ToList();
        while (parts.Count > 1 && int.TryParse(parts[^1], out var n) && n == 0)
            parts.RemoveAt(parts.Count - 1);
        return string.Join('.', parts);
    }

    public async Task UpdateLocalizationAsync(LocalizationPatch patch, CancellationToken ct = default)
    {
        var attributes = new Dictionary<string, string>();
        if (patch.PromotionalText != null) attributes["promotionalText"] = patch.PromotionalText;
        if (patch.Description != null) attributes["description"] = patch.Description;
        if (patch.WhatsNew != null) attributes["whatsNew"] = patch.WhatsNew;

        var body = JsonSerializer.Serialize(new
        {
            data = new
            {
                type = "appStoreVersionLocalizations",
                id = patch.LocalizationId,
                attributes,
            },
        });
        using var doc = await SendAsync(HttpMethod.Patch,
            $"/v1/appStoreVersionLocalizations/{Uri.EscapeDataString(patch.LocalizationId)}", body, ct);
    }

    private static string SummarizeError(string body)
    {
        try
        {
            using var doc = JsonDocument.Parse(body);
            if (doc.RootElement.TryGetProperty("errors", out var errors) && errors.ValueKind == JsonValueKind.Array)
            {
                var sb = new StringBuilder();
                foreach (var e in errors.EnumerateArray())
                {
                    var title = e.TryGetProperty("title", out var t) ? t.GetString() : "";
                    var detail = e.TryGetProperty("detail", out var d) ? d.GetString() : "";
                    var code = e.TryGetProperty("code", out var c) ? c.GetString() : "";
                    sb.AppendLine($"- [{code}] {title}: {detail}");
                }
                if (sb.Length > 0) return sb.ToString().TrimEnd();
            }
        }
        catch (JsonException) { }
        return Truncate(body, 1000);
    }

    private static string Truncate(string s, int max) => s.Length <= max ? s : s[..max] + "...";
}