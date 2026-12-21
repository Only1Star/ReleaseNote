using System.Net.Http.Headers;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;

namespace ReleaseNoteTool;

/// <summary>
/// 使用 Google 服务账号或 OAuth 用户凭据（authorized_user）下载 GoogleSheet：
/// - 凭据包含 Drive scope 时优先调用 Drive export 导出 xlsx；
/// - 凭据只有 spreadsheets.readonly / spreadsheets scope（或 Drive 返回 scope 不足）时，
///   改用 Google Sheets API 读取工作表数据并在本地生成 xlsx。
/// </summary>
public static class GoogleDriveClient
{
    public const string XlsxMimeType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

    private static readonly HttpClient Http = new() { Timeout = TimeSpan.FromMinutes(3) };

    private sealed class GoogleToken
    {
        public string AccessToken { get; init; } = "";
        public string ScopeText { get; init; } = "";
        public HashSet<string> Scopes { get; init; } = new(StringComparer.OrdinalIgnoreCase);
        public bool ScopeKnown => !string.IsNullOrWhiteSpace(ScopeText);
        public bool HasAnyScope(params string[] scopes) => scopes.Any(s => Scopes.Contains(s));
    }

    public static async Task DownloadXlsxAsync(
        GoogleServiceAccount auth,
        string fileId,
        string outputPath,
        Action<string>? log = null,
        CancellationToken ct = default)
    {
        if (auth.IsAuthorizedUser)
        {
            if (!auth.HasAuthorizedUserCredentials)
                throw new InvalidOperationException("Google authorized_user 凭据配置不完整（缺少 client_id、client_secret 或 refresh_token）");
        }
        else if (!auth.HasServiceAccountCredentials)
        {
            throw new InvalidOperationException("Google 服务账号配置不完整（缺少 client_email 或 private_key）");
        }
        if (string.IsNullOrWhiteSpace(fileId))
            throw new InvalidOperationException("releaseNoteId 为空");

        if (auth.IsAuthorizedUser)
            log?.Invoke("正在使用 OAuth 用户凭据 (authorized_user) 获取 Google 访问令牌...");
        else
            log?.Invoke($"正在获取 Google 访问令牌 ({auth.ClientEmail})...");
        var tokenUri = GoogleFixed.TokenUri;
        var token = await GetAccessTokenAsync(auth, tokenUri, ct);

        bool driveAllowed = !token.ScopeKnown || token.HasAnyScope(
            GoogleFixed.DriveScope, GoogleFixed.DriveReadonlyScope, GoogleFixed.DriveFileScope);
        bool sheetsAllowed = !token.ScopeKnown || token.HasAnyScope(
            GoogleFixed.SheetsScope, GoogleFixed.SheetsReadonlyScope);

        if (!driveAllowed && !sheetsAllowed)
        {
            throw new InvalidOperationException(
                "当前 Google 凭据 scope 不足，无法下载 GoogleSheet。\n" +
                $"已授权 scope: {(token.ScopeKnown ? token.ScopeText : "(未知)")}\n" +
                $"需要以下任意一种：{GoogleFixed.DriveScope}、{GoogleFixed.DriveReadonlyScope}、{GoogleFixed.DriveFileScope}、" +
                $"{GoogleFixed.SheetsReadonlyScope}、{GoogleFixed.SheetsScope}。\n" +
                "authorized_user 凭据请重新生成带相应 scope 的 refresh_token；服务账号请在 Google Cloud 启用 Drive/Sheets API。");
        }

        if (driveAllowed)
        {
            log?.Invoke("正在从 Google Drive 导出 xlsx...");
            var driveResult = await TryDriveExportAsync(token.AccessToken, fileId, outputPath, ct);
            if (driveResult.Success)
            {
                var size = new FileInfo(outputPath).Length;
                log?.Invoke($"GoogleSheet 已导出: {outputPath} ({FormatSize(size)})");
                return;
            }
            if (!driveResult.ScopeError || !sheetsAllowed)
                throw new InvalidOperationException(driveResult.ErrorMessage);

            log?.Invoke("Google Drive 导出失败：当前访问令牌缺少 Drive scope，改用 Google Sheets API 读取工作簿并生成 xlsx...");
        }
        else
        {
            log?.Invoke($"当前访问令牌 scope 仅含 Sheets 权限（{token.ScopeText}），改用 Google Sheets API 读取工作簿并生成 xlsx...");
        }

        await DownloadViaSheetsApiAsync(token.AccessToken, fileId, outputPath, log, ct);
    }

    private static async Task<(bool Success, bool ScopeError, string ErrorMessage)> TryDriveExportAsync(
        string accessToken, string fileId, string outputPath, CancellationToken ct)
    {
        var url = $"{GoogleFixed.DriveExportApiBase}/{Uri.EscapeDataString(fileId)}/export?mimeType={Uri.EscapeDataString(XlsxMimeType)}";
        using var req = new HttpRequestMessage(HttpMethod.Get, url);
        req.Headers.Authorization = new AuthenticationHeaderValue("Bearer", accessToken);
        using var resp = await Http.SendAsync(req, HttpCompletionOption.ResponseHeadersRead, ct);
        if (resp.IsSuccessStatusCode)
        {
            var bytes = await resp.Content.ReadAsByteArrayAsync(ct);
            Directory.CreateDirectory(Path.GetDirectoryName(Path.GetFullPath(outputPath))!);
            await File.WriteAllBytesAsync(outputPath, bytes, ct);
            return (true, false, "");
        }

        var body = await resp.Content.ReadAsStringAsync(ct);
        bool scopeError = (int)resp.StatusCode == 403 &&
                          (body.IndexOf("ACCESS_TOKEN_SCOPE_INSUFFICIENT", StringComparison.OrdinalIgnoreCase) >= 0 ||
                           body.IndexOf("insufficient authentication scopes", StringComparison.OrdinalIgnoreCase) >= 0);
        string msg = scopeError
            ? $"Google Drive 导出失败: HTTP 403 权限不足（当前凭据 scope 不含 Drive 权限）。\n{Truncate(body, 1000)}"
            : $"Google Drive 导出失败: HTTP {(int)resp.StatusCode} {resp.ReasonPhrase}\n{Truncate(body, 1000)}";
        return (false, scopeError, msg);
    }

    private static async Task DownloadViaSheetsApiAsync(
        string accessToken, string fileId, string outputPath, Action<string>? log, CancellationToken ct)
    {
        var encodedId = Uri.EscapeDataString(fileId);
        using var metaReq = new HttpRequestMessage(HttpMethod.Get, $"{GoogleFixed.SheetsApiBase}/{encodedId}?includeGridData=false");
        metaReq.Headers.Authorization = new AuthenticationHeaderValue("Bearer", accessToken);
        using var metaResp = await Http.SendAsync(metaReq, HttpCompletionOption.ResponseHeadersRead, ct);
        var metaBody = await metaResp.Content.ReadAsStringAsync(ct);
        if (!metaResp.IsSuccessStatusCode)
            throw new InvalidOperationException(BuildSheetsApiError("读取 GoogleSheet 元数据失败", metaResp, metaBody));

        var sheetDefs = new List<(string Title, int Index)>();
        using (var metaDoc = JsonDocument.Parse(metaBody))
        {
            var root = metaDoc.RootElement;
            if (root.TryGetProperty("sheets", out var sheetsEl) && sheetsEl.ValueKind == JsonValueKind.Array)
            {
                int order = 0;
                foreach (var sheetEl in sheetsEl.EnumerateArray())
                {
                    if (sheetEl.ValueKind != JsonValueKind.Object) continue;
                    if (!sheetEl.TryGetProperty("properties", out var props) || props.ValueKind != JsonValueKind.Object) continue;
                    var title = props.TryGetProperty("title", out var titleEl) && titleEl.ValueKind == JsonValueKind.String
                        ? titleEl.GetString() ?? ""
                        : "";
                    if (title.Length == 0) continue;
                    int index = order;
                    if (props.TryGetProperty("index", out var indexEl) && indexEl.ValueKind == JsonValueKind.Number && indexEl.TryGetInt32(out var parsedIndex))
                        index = parsedIndex;
                    sheetDefs.Add((title, index));
                    order++;
                }
            }
        }
        if (sheetDefs.Count == 0)
            throw new InvalidOperationException("GoogleSheet 中没有找到任何工作表");
        sheetDefs.Sort((a, b) => a.Index.CompareTo(b.Index));

        var result = new List<(string Name, List<List<string?>> Rows)>();
        foreach (var (title, _) in sheetDefs)
        {
            log?.Invoke($"正在通过 Google Sheets API 读取工作表 \"{title}\"...");
            // 只传工作表名作为 range 表示读取该工作表全部数据
            var range = "'" + title.Replace("'", "''") + "'";
            var valuesUrl = $"{GoogleFixed.SheetsApiBase}/{encodedId}/values/{Uri.EscapeDataString(range)}" +
                            "?majorDimension=ROWS&valueRenderOption=FORMATTED_VALUE&dateTimeRenderOption=FORMATTED_STRING";
            using var valReq = new HttpRequestMessage(HttpMethod.Get, valuesUrl);
            valReq.Headers.Authorization = new AuthenticationHeaderValue("Bearer", accessToken);
            using var valResp = await Http.SendAsync(valReq, HttpCompletionOption.ResponseHeadersRead, ct);
            var valBody = await valResp.Content.ReadAsStringAsync(ct);
            if (!valResp.IsSuccessStatusCode)
                throw new InvalidOperationException(BuildSheetsApiError($"读取工作表 \"{title}\" 失败", valResp, valBody));
            var rows = ParseValuesJson(valBody);
            result.Add((title, rows));
            log?.Invoke($"已读取工作表 \"{title}\": {rows.Count} 行");
        }

        XlsxWriter.WriteFile(outputPath, result);
        var size = new FileInfo(outputPath).Length;
        log?.Invoke($"GoogleSheet 已通过 Google Sheets API 导出: {outputPath} ({FormatSize(size)})");
    }

    private static List<List<string?>> ParseValuesJson(string body)
    {
        var rows = new List<List<string?>>();
        using var doc = JsonDocument.Parse(body);
        var root = doc.RootElement;
        if (root.ValueKind != JsonValueKind.Object || !root.TryGetProperty("values", out var values) || values.ValueKind != JsonValueKind.Array)
            return rows;
        foreach (var rowEl in values.EnumerateArray())
        {
            var row = new List<string?>();
            if (rowEl.ValueKind == JsonValueKind.Array)
            {
                foreach (var cellEl in rowEl.EnumerateArray())
                    row.Add(JsonCellToString(cellEl));
            }
            rows.Add(row);
        }
        return rows;
    }

    private static string? JsonCellToString(JsonElement cellEl)
    {
        switch (cellEl.ValueKind)
        {
            case JsonValueKind.String: return cellEl.GetString();
            case JsonValueKind.Number: return cellEl.GetRawText();
            case JsonValueKind.True: return "TRUE";
            case JsonValueKind.False: return "FALSE";
            case JsonValueKind.Null:
            case JsonValueKind.Undefined: return null;
            default: return cellEl.ToString();
        }
    }

    private static string BuildSheetsApiError(string prefix, HttpResponseMessage resp, string body)
    {
        string detail = "";
        try
        {
            using var doc = JsonDocument.Parse(body);
            if (doc.RootElement.TryGetProperty("error", out var err) && err.ValueKind == JsonValueKind.Object &&
                err.TryGetProperty("message", out var msgEl) && msgEl.ValueKind == JsonValueKind.String)
            {
                detail = msgEl.GetString() ?? "";
            }
        }
        catch { /* 保留原始 body */ }

        string hint = "";
        if ((int)resp.StatusCode == 403)
        {
            if (body.IndexOf("SERVICE_DISABLED", StringComparison.OrdinalIgnoreCase) >= 0 ||
                body.IndexOf("has not been used in project", StringComparison.OrdinalIgnoreCase) >= 0 ||
                body.IndexOf("is disabled", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                hint = "\n提示：该 Google Cloud 项目尚未启用 Google Sheets API，请启用后重试，或改用带 drive.readonly scope 的凭据。";
            }
            else if (body.IndexOf("ACCESS_TOKEN_SCOPE_INSUFFICIENT", StringComparison.OrdinalIgnoreCase) >= 0 ||
                     body.IndexOf("insufficient authentication scopes", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                hint = "\n提示：当前凭据 scope 缺少 spreadsheets.readonly / spreadsheets 权限（或 GoogleSheet 未授权给该账号）。";
            }
        }
        if (detail.Length > 0)
            return $"{prefix}: HTTP {(int)resp.StatusCode} {detail}{hint}\n{Truncate(body, 1000)}";
        return $"{prefix}: HTTP {(int)resp.StatusCode} {resp.ReasonPhrase}{hint}\n{Truncate(body, 1000)}";
    }

    private static async Task<GoogleToken> GetAccessTokenAsync(GoogleServiceAccount auth, string tokenUri, CancellationToken ct)
    {
        string body;
        if (auth.IsAuthorizedUser)
        {
            // authorized_user 格式：用 refresh_token + client_id/client_secret 换取 access_token
            using var content = new FormUrlEncodedContent(new Dictionary<string, string>
            {
                ["client_id"] = auth.ClientId ?? "",
                ["client_secret"] = auth.ClientSecret ?? "",
                ["refresh_token"] = auth.RefreshToken ?? "",
                ["grant_type"] = "refresh_token",
            });
            using var resp = await Http.PostAsync(tokenUri, content, ct);
            body = await resp.Content.ReadAsStringAsync(ct);
            if (!resp.IsSuccessStatusCode)
            {
                var hint = body.IndexOf("invalid_grant", StringComparison.OrdinalIgnoreCase) >= 0
                    ? "\n提示：refresh_token 可能已过期、被撤销或无效，请重新生成 authorized_user JSON 后导入。"
                    : "";
                throw new InvalidOperationException($"获取 Google 访问令牌失败 (authorized_user): HTTP {(int)resp.StatusCode}\n{Truncate(body, 1000)}{hint}");
            }
        }
        else
        {
            var now = DateTimeOffset.UtcNow.ToUnixTimeSeconds();
            var header = JsonSerializer.Serialize(new Dictionary<string, object>
            {
                ["alg"] = "RS256",
                ["typ"] = "JWT",
            });
            var payload = JsonSerializer.Serialize(new Dictionary<string, object>
            {
                ["iss"] = auth.ClientEmail,
                ["scope"] = GoogleFixed.DriveScope,
                ["aud"] = tokenUri,
                ["iat"] = now,
                ["exp"] = now + 3600,
            });
            var signingInput = Base64UrlEncode(Encoding.UTF8.GetBytes(header)) + "." + Base64UrlEncode(Encoding.UTF8.GetBytes(payload));

            using var rsa = RSA.Create();
            rsa.ImportFromPem(auth.PrivateKey);
            var signature = rsa.SignData(Encoding.UTF8.GetBytes(signingInput), HashAlgorithmName.SHA256, RSASignaturePadding.Pkcs1);
            var assertion = signingInput + "." + Base64UrlEncode(signature);

            using var content = new FormUrlEncodedContent(new Dictionary<string, string>
            {
                ["grant_type"] = "urn:ietf:params:oauth:grant-type:jwt-bearer",
                ["assertion"] = assertion,
            });
            using var resp = await Http.PostAsync(tokenUri, content, ct);
            body = await resp.Content.ReadAsStringAsync(ct);
            if (!resp.IsSuccessStatusCode)
                throw new InvalidOperationException($"获取 Google 访问令牌失败: HTTP {(int)resp.StatusCode}\n{Truncate(body, 1000)}");
        }

        using var doc = JsonDocument.Parse(body);
        if (!doc.RootElement.TryGetProperty("access_token", out var tokenEl) || tokenEl.ValueKind != JsonValueKind.String)
            throw new InvalidOperationException("Google 令牌响应中没有 access_token");
        var accessToken = tokenEl.GetString() ?? "";
        var scopeText = doc.RootElement.TryGetProperty("scope", out var scopeEl) && scopeEl.ValueKind == JsonValueKind.String
            ? scopeEl.GetString() ?? ""
            : "";
        var scopes = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var part in scopeText.Split(' ', StringSplitOptions.RemoveEmptyEntries))
            scopes.Add(part.Trim());
        return new GoogleToken { AccessToken = accessToken, ScopeText = scopeText, Scopes = scopes };
    }

    public static string Base64UrlEncode(byte[] bytes)
        => Convert.ToBase64String(bytes).TrimEnd('=').Replace('+', '-').Replace('/', '_');

    private static string Truncate(string s, int max) => s.Length <= max ? s : s[..max] + "...";

    private static string FormatSize(long size)
        => size < 1024 ? $"{size} B" : size < 1024 * 1024 ? $"{size / 1024.0:F1} KB" : $"{size / 1024.0 / 1024.0:F2} MB";
}