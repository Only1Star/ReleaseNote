using System.Diagnostics;
using System.IO.Compression;
using System.Net;
using System.Net.Http;
using System.Reflection;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace ReleaseNoteTool;

/// <summary>更新清单/Release 描述的新版本信息。</summary>
public sealed class UpdateInfo
{
    public Version Version { get; init; } = new(1, 0, 0, 0);
    public string VersionText { get; init; } = "";
    public string Url { get; init; } = "";
    public string Notes { get; init; } = "";
    public string? Sha256 { get; init; }
    public string ManifestLocation { get; init; } = "";
    /// <summary>Release 页面地址（GitHub Release 模式下用于弹窗显示和手动下载）。</summary>
    public string ReleasePageUrl { get; init; } = "";
    /// <summary>Git 仓库地址（更新弹窗中以超链接显示，点击打开）。</summary>
    public string RepositoryUrl { get; init; } = "";
}

/// <summary>已下载并解压好、可用于覆盖安装的更新包。</summary>
public sealed class PreparedUpdate
{
    public string VersionText { get; init; } = "";
    public string WorkDir { get; init; } = "";
    public string PackageDir { get; init; } = "";
    public string DownloadUrl { get; init; } = "";
}

/// <summary>
/// 检查/下载/安装更新。
/// 默认使用 GitHub Release 模式：将 GitHub 仓库/tag 作为更新标志，取仓库中版本号最大的 Release，
/// tag_name（如 v1.0.1）作为版本号，Release 正文作为更新说明，Release 附件中的
/// ReleaseNoteTool-*-win-x64.zip（或 ReleaseNoteTool*.exe）作为更新包，附件 digest 用作 SHA256 校验。
/// 同时兼容旧版更新清单 JSON：
/// {
///   "version": "1.0.1",
///   "url": "https://example.com/ReleaseNoteTool-1.0.1.zip",  // 也可为 .exe 或相对清单的路径
///   "notes": "更新说明",
///   "sha256": "可选的安装包 SHA256"
/// }
/// </summary>
public static class UpdateService
{
    /// <summary>默认更新来源（公开 GitHub 仓库）。</summary>
    public const string DefaultGitHubRepo = "Only1Star/ReleaseNote";
    public const string DefaultSource = "https://github.com/" + DefaultGitHubRepo;

    public static Version CurrentVersion { get; } = ReadCurrentVersion();

    public static string CurrentVersionText { get; } = FormatVersion(CurrentVersion);

    private static readonly HttpClient Http = CreateHttpClient();

    private static HttpClient CreateHttpClient()
    {
        var client = new HttpClient { Timeout = TimeSpan.FromMinutes(10) };
        try
        {
            // GitHub API 强制要求 User-Agent；CurrentVersionText 必须在 Http 之前初始化
            client.DefaultRequestHeaders.UserAgent.ParseAdd("ReleaseNoteTool/" + (string.IsNullOrWhiteSpace(CurrentVersionText) ? "1.0" : CurrentVersionText));
        }
        catch { /* 忽略无效 User-Agent */ }
        return client;
    }

    private static Version ReadCurrentVersion()
    {
        var asm = Assembly.GetExecutingAssembly();
        var info = asm.GetCustomAttribute<AssemblyInformationalVersionAttribute>()?.InformationalVersion;
        if (!string.IsNullOrWhiteSpace(info) && TryParseVersion(info, out var parsed))
            return parsed;
        var v = asm.GetName().Version ?? new Version(1, 0, 0, 0);
        return new Version(Math.Max(v.Major, 0), Math.Max(v.Minor, 0), Math.Max(v.Build, 0), Math.Max(v.Revision, 0));
    }

    private static string FormatVersion(Version v)
    {
        if (v.Revision > 0) return $"{v.Major}.{v.Minor}.{Math.Max(v.Build, 0)}.{v.Revision}";
        return $"{v.Major}.{v.Minor}.{Math.Max(v.Build, 0)}";
    }

    public static bool TryParseVersion(string? text, out Version version)
    {
        version = new Version(0, 0, 0, 0);
        if (string.IsNullOrWhiteSpace(text)) return false;
        var s = text.Trim();
        if (s.StartsWith("v", StringComparison.OrdinalIgnoreCase)) s = s[1..];
        int cut = s.IndexOfAny(new[] { '-', '+', ' ' });
        if (cut >= 0) s = s[..cut];
        var parts = s.Split('.');
        if (parts.Length < 2) return false;
        if (!int.TryParse(parts[0], out var major) || !int.TryParse(parts[1], out var minor)) return false;
        int build = 0, revision = 0;
        if (parts.Length >= 3 && !int.TryParse(parts[2], out build)) return false;
        if (parts.Length >= 4 && !int.TryParse(parts[3], out revision)) return false;
        if (major < 0 || minor < 0 || build < 0 || revision < 0) return false;
        version = new Version(major, minor, build, revision);
        return true;
    }

    public static bool IsNewer(Version candidate, Version current) => candidate > current;

    /// <summary>空白来源回退到默认 GitHub 仓库。</summary>
    public static string ResolveSource(string? source)
        => string.IsNullOrWhiteSpace(source) ? DefaultSource : source.Trim();

    /// <summary>
    /// 检查更新并比较版本。有比当前更新的版本时返回 UpdateInfo，否则返回 null。
    /// source 支持：GitHub 仓库（Only1Star/ReleaseNote 或 https://github.com/Only1Star/ReleaseNote）、
    /// GitHub Release/API 地址；为空时使用默认仓库。也兼容旧版更新清单 JSON 的 http/https URL、本地路径或 UNC 共享路径。
    /// </summary>
    public static async Task<UpdateInfo?> CheckForUpdateAsync(string? source, CancellationToken ct = default)
    {
        source = ResolveSource(source);
        if (TryParseGitHubRepo(source, out var owner, out var repo))
            return await CheckGitHubReleaseAsync(source, owner, repo, ct);

        var (json, localDir) = await ReadManifestTextAsync(source, ct);
        using var doc = JsonDocument.Parse(json);
        var root = doc.RootElement;
        if (root.ValueKind != JsonValueKind.Object)
            throw new InvalidOperationException("更新清单格式错误：根节点应为 JSON 对象");

        var versionText = GetString(root, "version");
        if (string.IsNullOrWhiteSpace(versionText))
            throw new InvalidOperationException("更新清单缺少 version 字段");
        if (!TryParseVersion(versionText, out var version))
            throw new InvalidOperationException("更新清单中的 version 格式无效: " + versionText);

        var rawUrl = GetString(root, "url", "downloadUrl", "packageUrl");
        if (string.IsNullOrWhiteSpace(rawUrl))
            throw new InvalidOperationException("更新清单缺少 url 字段");

        var notes = GetString(root, "notes", "releaseNotes", "changelog");
        var sha256 = GetString(root, "sha256", "checksum");
        var resolvedUrl = ResolvePackageLocation(rawUrl, source, localDir);

        if (!IsNewer(version, CurrentVersion))
            return null;

        return new UpdateInfo
        {
            Version = version,
            VersionText = FormatVersion(version),
            Url = resolvedUrl,
            Notes = notes,
            Sha256 = string.IsNullOrWhiteSpace(sha256) ? null : sha256,
            ManifestLocation = source,
        };
    }

    /// <summary>
    /// 从 GitHub 仓库的 Releases 中取版本号最大的正式/预发布 Release（忽略 draft）。
    /// 使用 github.com 的 releases.atom 与 expanded_assets 页面，不调用 api.github.com，避免匿名 API 频率限制。
    /// </summary>
    private static async Task<UpdateInfo?> CheckGitHubReleaseAsync(string source, string owner, string repo, CancellationToken ct)
    {
        var feedUrl = $"https://github.com/{Uri.EscapeDataString(owner)}/{Uri.EscapeDataString(repo)}/releases.atom";
        var feedXml = await FetchTextAsync(feedUrl, "application/atom+xml, application/xml, text/xml;q=0.9, */*;q=0.8", ct);

        XDocument feed;
        try
        {
            feed = XDocument.Parse(feedXml);
        }
        catch (Exception ex)
        {
            throw new InvalidOperationException("解析 GitHub Release 列表失败: " + ex.Message);
        }

        XNamespace ns = "http://www.w3.org/2005/Atom";
        Version? bestVersion = null;
        string bestTag = "";
        string bestNotesHtml = "";
        string bestReleasePage = "";
        foreach (var entry in feed.Root?.Elements(ns + "entry") ?? Enumerable.Empty<XElement>())
        {
            var href = entry.Elements(ns + "link")
                .Select(l => (string?)l.Attribute("href"))
                .FirstOrDefault(h => !string.IsNullOrWhiteSpace(h) && h.Contains("/releases/tag/", StringComparison.OrdinalIgnoreCase))
                ?? "";
            var tag = ExtractTagFromReleaseUrl(href);
            if (tag.Length == 0)
                tag = (string?)entry.Element(ns + "title") ?? "";
            if (!TryParseVersion(tag, out var version)) continue;
            if (bestVersion != null && version <= bestVersion) continue;

            bestVersion = version;
            bestTag = tag.Trim();
            bestNotesHtml = (string?)entry.Element(ns + "content") ?? "";
            bestReleasePage = href.StartsWith("http://", StringComparison.OrdinalIgnoreCase) ||
                              href.StartsWith("https://", StringComparison.OrdinalIgnoreCase)
                ? href
                : $"https://github.com/{(href.StartsWith("/") ? "" : "/")}{href}";
        }
        if (bestVersion == null)
            throw new InvalidOperationException($"GitHub 仓库 {owner}/{repo} 中没有找到带版本号的 Release（tag 示例: v1.0.1）");

        if (!IsNewer(bestVersion, CurrentVersion))
            return null;

        var (assetUrl, assetDigest) = await SelectReleaseAssetAsync(owner, repo, bestTag, bestVersion, ct);
        var releasePageUrl = string.IsNullOrWhiteSpace(bestReleasePage)
            ? $"https://github.com/{owner}/{repo}/releases/tag/{Uri.EscapeDataString(bestTag)}"
            : bestReleasePage;

        string? sha256 = null;
        if (!string.IsNullOrWhiteSpace(assetDigest))
        {
            var d = assetDigest.Trim();
            if (d.StartsWith("sha256:", StringComparison.OrdinalIgnoreCase)) d = d[7..].Trim();
            if (d.Length > 0) sha256 = d;
        }

        return new UpdateInfo
        {
            Version = bestVersion,
            VersionText = FormatVersion(bestVersion),
            Url = assetUrl,
            Notes = HtmlToText(bestNotesHtml),
            Sha256 = sha256,
            ManifestLocation = source,
            ReleasePageUrl = releasePageUrl,
            RepositoryUrl = $"https://github.com/{owner}/{repo}",
        };
    }

    private static string ExtractTagFromReleaseUrl(string url)
    {
        const string marker = "/releases/tag/";
        int idx = url.IndexOf(marker, StringComparison.OrdinalIgnoreCase);
        if (idx < 0) return "";
        var tag = url[(idx + marker.Length)..];
        int cut = tag.IndexOfAny(new[] { '/', '?', '#' });
        if (cut >= 0) tag = tag[..cut];
        return Uri.UnescapeDataString(tag);
    }

    /// <summary>
    /// 从 Release 页面附件列表选择更新包并读取 digest；优先 ReleaseNoteTool-*-win-x64.zip，
    /// 其次普通 zip，再次非 Setup 的 ReleaseNoteTool*.exe。页面请求失败时回退到约定文件名。
    /// </summary>
    private static async Task<(string DownloadUrl, string Digest)> SelectReleaseAssetAsync(
        string owner, string repo, string tag, Version version, CancellationToken ct)
    {
        string? html = null;
        var assetsUrl = $"https://github.com/{Uri.EscapeDataString(owner)}/{Uri.EscapeDataString(repo)}/releases/expanded_assets/{Uri.EscapeDataString(tag)}";
        try
        {
            html = await FetchTextAsync(assetsUrl, "text/html, application/xhtml+xml;q=0.9, */*;q=0.8", ct);
        }
        catch
        {
            // 页面结构/网络异常时回退到约定下载地址（与发布步骤中的附件命名一致）
        }

        if (html != null)
        {
            var candidates = ParseExpandedAssets(html);
            if (candidates.Count == 0)
                throw new InvalidOperationException(
                    $"GitHub Release {tag} 未上传可用的更新包附件（需要 ReleaseNoteTool-*-win-x64.zip 或 ReleaseNoteTool*.exe，且不能是 Setup 安装包）");
            var best = candidates.OrderBy(c => c.Priority).First();
            return (best.Url, best.Digest);
        }

        var fallbackName = $"ReleaseNoteTool-{FormatVersion(version)}-win-x64.zip";
        var fallbackUrl = $"https://github.com/{owner}/{repo}/releases/download/{Uri.EscapeDataString(tag)}/{Uri.EscapeDataString(fallbackName)}";
        return (fallbackUrl, "");
    }

    private static List<(string Name, string Url, string Digest, int Priority)> ParseExpandedAssets(string html)
    {
        var result = new List<(string Name, string Url, string Digest, int Priority)>();
        foreach (var block in html.Split("<li", StringSplitOptions.RemoveEmptyEntries))
        {
            string? href = null;
            foreach (Match m in Regex.Matches(block, "href=\"([^\"]+)\""))
            {
                var candidate = WebUtility.HtmlDecode(m.Groups[1].Value);
                if (candidate.IndexOf("/releases/download/", StringComparison.OrdinalIgnoreCase) < 0) continue;
                href = candidate;
                break;
            }
            if (href == null) continue;

            var path = href;
            if (Uri.TryCreate(href, UriKind.Absolute, out var abs)) path = abs.AbsolutePath;
            if (!Uri.TryCreate("https://github.com" + (path.StartsWith("/") ? path : "/" + path), UriKind.Absolute, out var fullUri)) continue;
            var name = Uri.UnescapeDataString(fullUri.Segments[^1]);
            int priority = GetAssetPriority(name);
            if (priority < 0) continue;

            var digestMatch = Regex.Match(block, "sha256:([0-9a-fA-F]{64})");
            var digest = digestMatch.Success ? "sha256:" + digestMatch.Groups[1].Value : "";
            result.Add((name, fullUri.AbsoluteUri, digest, priority));
        }
        return result;
    }

    private static int GetAssetPriority(string name)
    {
        if (name.IndexOf("setup", StringComparison.OrdinalIgnoreCase) >= 0) return -1;
        if (name.EndsWith(".zip", StringComparison.OrdinalIgnoreCase))
            return name.IndexOf("win-x64", StringComparison.OrdinalIgnoreCase) >= 0 ? 0 : 1;
        if (name.EndsWith(".exe", StringComparison.OrdinalIgnoreCase))
            return name.IndexOf("ReleaseNoteTool", StringComparison.OrdinalIgnoreCase) >= 0 ? 2 : -1;
        return -1;
    }

    private static async Task<string> FetchTextAsync(string url, string accept, CancellationToken ct)
    {
        using var req = new HttpRequestMessage(HttpMethod.Get, url);
        req.Headers.TryAddWithoutValidation("Accept", accept);
        req.Headers.TryAddWithoutValidation("Cache-Control", "no-cache");
        req.Headers.TryAddWithoutValidation("Pragma", "no-cache");

        using var timeout = CancellationTokenSource.CreateLinkedTokenSource(ct);
        timeout.CancelAfter(TimeSpan.FromSeconds(30));
        using var resp = await Http.SendAsync(req, HttpCompletionOption.ResponseHeadersRead, timeout.Token);
        var body = await resp.Content.ReadAsStringAsync(timeout.Token);
        if (!resp.IsSuccessStatusCode)
        {
            string hint = (int)resp.StatusCode == 404
                ? "\n请确认 GitHub 仓库地址正确、仓库为公开且已发布 Release。"
                : "";
            throw new InvalidOperationException($"获取 GitHub Release 信息失败: HTTP {(int)resp.StatusCode} {resp.ReasonPhrase}{hint}\n{Truncate(body, 200)}");
        }
        return body;
    }

    private static string HtmlToText(string? html)
    {
        if (string.IsNullOrWhiteSpace(html)) return "";
        var s = Regex.Replace(html, @"<\s*br\s*/?\s*>", "\n", RegexOptions.IgnoreCase);
        s = Regex.Replace(s, @"<\s*/\s*(p|div|li|h[1-6]|tr)\s*>", "\n", RegexOptions.IgnoreCase);
        s = Regex.Replace(s, @"<[^>]+>", "");
        s = WebUtility.HtmlDecode(s);
        s = s.Replace("\r\n", "\n").Replace('\r', '\n');
        s = Regex.Replace(s, @"\n{3,}", "\n\n");
        return s.Trim();
    }

    /// <summary>识别 GitHub 仓库地址：owner/repo、https://github.com/owner/repo、https://api.github.com/repos/owner/repo 等。</summary>
    private static bool TryParseGitHubRepo(string source, out string owner, out string repo)
    {
        owner = "";
        repo = "";
        var s = source.Trim();
        if (s.Length == 0) return false;

        // 纯 owner/repo 形式（不含路径分隔符、不含冒号）
        if (s.IndexOfAny(new[] { '/', '\\' }) >= 0 && s.IndexOf(':') < 0 && s.IndexOf('\\') < 0)
        {
            var parts = s.Split('/');
            if (parts.Length == 2 && IsGitHubName(parts[0]) && IsGitHubName(parts[1]))
            {
                owner = parts[0];
                repo = parts[1].EndsWith(".git", StringComparison.OrdinalIgnoreCase) ? parts[1][..^4] : parts[1];
                return IsGitHubName(repo);
            }
            return false;
        }

        if (!Uri.TryCreate(s, UriKind.Absolute, out var uri)) return false;
        bool isGitHub = uri.Host.Equals("github.com", StringComparison.OrdinalIgnoreCase)
                        || uri.Host.Equals("www.github.com", StringComparison.OrdinalIgnoreCase)
                        || uri.Host.Equals("api.github.com", StringComparison.OrdinalIgnoreCase);
        if (!isGitHub) return false;

        var segments = uri.AbsolutePath.Trim('/').Split('/', StringSplitOptions.RemoveEmptyEntries);
        int offset = uri.Host.Equals("api.github.com", StringComparison.OrdinalIgnoreCase) ? 1 : 0;
        if (offset == 1 && (segments.Length == 0 || !segments[0].Equals("repos", StringComparison.OrdinalIgnoreCase)))
            return false;
        if (segments.Length < offset + 2) return false;
        var o = segments[offset];
        var r = segments[offset + 1];
        if (r.EndsWith(".git", StringComparison.OrdinalIgnoreCase)) r = r[..^4];
        if (!IsGitHubName(o) || !IsGitHubName(r)) return false;
        owner = o;
        repo = r;
        return true;
    }

    private static bool IsGitHubName(string s)
    {
        if (string.IsNullOrEmpty(s) || s.StartsWith('.') || s.EndsWith('.')) return false;
        foreach (var ch in s)
        {
            if (!(char.IsLetterOrDigit(ch) || ch == '-' || ch == '_' || ch == '.')) return false;
        }
        return true;
    }

    private static string Truncate(string s, int max) => s.Length <= max ? s : s[..max] + "...";

    private static async Task<(string Json, string? LocalDir)> ReadManifestTextAsync(string location, CancellationToken ct)
    {
        if (IsHttpUrl(location))
        {
            using var req = new HttpRequestMessage(HttpMethod.Get, location);
            req.Headers.TryAddWithoutValidation("Cache-Control", "no-cache");
            req.Headers.TryAddWithoutValidation("Pragma", "no-cache");
            using var timeout = CancellationTokenSource.CreateLinkedTokenSource(ct);
            timeout.CancelAfter(TimeSpan.FromSeconds(30));
            using var resp = await Http.SendAsync(req, HttpCompletionOption.ResponseHeadersRead, timeout.Token);
            if (!resp.IsSuccessStatusCode)
                throw new InvalidOperationException($"获取更新清单失败: HTTP {(int)resp.StatusCode} {resp.ReasonPhrase}");
            var json = await resp.Content.ReadAsStringAsync(timeout.Token);
            return (json, null);
        }

        var path = LocalPathFromLocation(location);
        if (!File.Exists(path))
            throw new FileNotFoundException("找不到更新清单文件: " + path);
        return (await File.ReadAllTextAsync(path, ct), Path.GetDirectoryName(Path.GetFullPath(path)));
    }

    private static string ResolvePackageLocation(string rawUrl, string manifestLocation, string? localDir)
    {
        rawUrl = rawUrl.Trim();
        if (IsHttpUrl(rawUrl)) return rawUrl;
        if (rawUrl.StartsWith("file:", StringComparison.OrdinalIgnoreCase)) return LocalPathFromLocation(rawUrl);
        if (IsHttpUrl(manifestLocation))
        {
            var baseUri = new Uri(manifestLocation, UriKind.Absolute);
            var resolved = new Uri(baseUri, rawUrl);
            if (resolved.Scheme != Uri.UriSchemeHttp && resolved.Scheme != Uri.UriSchemeHttps)
                throw new InvalidOperationException("更新清单中的 url 协议不受支持: " + resolved.Scheme);
            return resolved.AbsoluteUri;
        }
        if (Path.IsPathRooted(rawUrl)) return rawUrl;
        var dir = localDir ?? Path.GetDirectoryName(Path.GetFullPath(manifestLocation)) ?? Environment.CurrentDirectory;
        return Path.GetFullPath(Path.Combine(dir, rawUrl));
    }

    private static string LocalPathFromLocation(string location)
    {
        if (location.StartsWith("file:", StringComparison.OrdinalIgnoreCase))
        {
            try { return new Uri(location).LocalPath; }
            catch { return location; }
        }
        return Path.GetFullPath(location);
    }

    private static bool IsHttpUrl(string s)
        => s.StartsWith("http://", StringComparison.OrdinalIgnoreCase) ||
           s.StartsWith("https://", StringComparison.OrdinalIgnoreCase);

    private static string GetString(JsonElement obj, params string[] names)
    {
        foreach (var name in names)
        {
            foreach (var prop in obj.EnumerateObject())
            {
                if (string.Equals(prop.Name, name, StringComparison.OrdinalIgnoreCase))
                {
                    if (prop.Value.ValueKind == JsonValueKind.String) return prop.Value.GetString() ?? "";
                    if (prop.Value.ValueKind == JsonValueKind.Number) return prop.Value.GetRawText();
                }
            }
        }
        return "";
    }

    /// <summary>下载更新包到用户目录的 update 临时目录，校验并解压（zip 或单个 exe）。</summary>
    public static async Task<PreparedUpdate> DownloadAndPrepareAsync(
        UpdateInfo info, Action<string>? progress = null, CancellationToken ct = default)
    {
        var safeVersion = SanitizeFileName(info.VersionText);
        var baseDir = Path.Combine(AppPaths.UpdateDir, safeVersion.Length == 0 ? "latest" : safeVersion);
        if (Directory.Exists(baseDir))
        {
            try { Directory.Delete(baseDir, true); }
            catch
            {
                baseDir = Path.Combine(AppPaths.UpdateDir, $"{safeVersion}_{DateTime.Now:yyyyMMddHHmmss}");
            }
        }
        Directory.CreateDirectory(baseDir);

        var downloadPath = Path.Combine(baseDir, "download.bin");
        progress?.Invoke($"正在下载更新包: {info.Url}");
        if (IsHttpUrl(info.Url))
        {
            using var resp = await Http.GetAsync(info.Url, HttpCompletionOption.ResponseHeadersRead, ct);
            if (!resp.IsSuccessStatusCode)
                throw new InvalidOperationException($"下载更新包失败: HTTP {(int)resp.StatusCode} {resp.ReasonPhrase}");
            await using var src = await resp.Content.ReadAsStreamAsync(ct);
            await using var dst = File.Create(downloadPath);
            await src.CopyToAsync(dst, ct);
        }
        else
        {
            var localPath = LocalPathFromLocation(info.Url);
            if (!File.Exists(localPath))
                throw new FileNotFoundException("找不到更新包文件: " + localPath);
            File.Copy(localPath, downloadPath, true);
        }

        var size = new FileInfo(downloadPath).Length;
        if (size == 0) throw new InvalidOperationException("下载的更新包为空");
        progress?.Invoke($"更新包下载完成 ({FormatSize(size)})，正在校验...");

        if (!string.IsNullOrWhiteSpace(info.Sha256))
        {
            var expected = info.Sha256.Trim();
            if (expected.StartsWith("sha256:", StringComparison.OrdinalIgnoreCase)) expected = expected[7..].Trim();
            await using var fs = File.OpenRead(downloadPath);
            var actual = Convert.ToHexString(await SHA256.HashDataAsync(fs, ct));
            if (!string.Equals(expected, actual, StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException($"更新包 SHA256 校验失败\r\n期望: {expected}\r\n实际: {actual}");
        }

        var packageDir = Path.Combine(baseDir, "package");
        Directory.CreateDirectory(packageDir);

        var kind = await DetectPackageKindAsync(downloadPath, info.Url, ct);
        if (kind == PackageKind.Zip)
        {
            progress?.Invoke("正在解压更新包...");
            ExtractZipSafely(downloadPath, packageDir);
        }
        else
        {
            File.Copy(downloadPath, Path.Combine(packageDir, "ReleaseNoteTool.exe"), true);
        }

        var sourceDir = FindPackageRoot(packageDir);
        try { File.Delete(downloadPath); } catch { /* 不影响更新 */ }
        progress?.Invoke($"更新包已准备完成: {sourceDir}");
        return new PreparedUpdate
        {
            VersionText = info.VersionText,
            WorkDir = baseDir,
            PackageDir = sourceDir,
            DownloadUrl = info.Url,
        };
    }

    private enum PackageKind { Unknown, Zip, Exe }

    private static async Task<PackageKind> DetectPackageKindAsync(string filePath, string url, CancellationToken ct)
    {
        var ext = "";
        try
        {
            if (IsHttpUrl(url)) ext = Path.GetExtension(new Uri(url).AbsolutePath);
            else ext = Path.GetExtension(LocalPathFromLocation(url));
        }
        catch { /* 忽略 */ }

        var head = new byte[4];
        await using (var fs = File.OpenRead(filePath))
        {
            var read = await fs.ReadAsync(head.AsMemory(0, head.Length), ct);
            if (read >= 2 && head[0] == (byte)'M' && head[1] == (byte)'Z')
                return PackageKind.Exe;
            if (read >= 4 && head[0] == (byte)'P' && head[1] == (byte)'K')
                return PackageKind.Zip;
        }
        if (string.Equals(ext, ".zip", StringComparison.OrdinalIgnoreCase)) return PackageKind.Zip;
        if (string.Equals(ext, ".exe", StringComparison.OrdinalIgnoreCase)) return PackageKind.Exe;
        throw new InvalidOperationException("无法识别的更新包格式（仅支持 .zip 或 .exe）");
    }

    private static void ExtractZipSafely(string zipPath, string destDir)
    {
        var destFull = Path.GetFullPath(destDir);
        var destPrefix = destFull.EndsWith(Path.DirectorySeparatorChar) ? destFull : destFull + Path.DirectorySeparatorChar;
        using var archive = ZipFile.OpenRead(zipPath);
        foreach (var entry in archive.Entries)
        {
            var target = Path.GetFullPath(Path.Combine(destFull, entry.FullName));
            if (!target.StartsWith(destPrefix, StringComparison.OrdinalIgnoreCase) &&
                !string.Equals(target, destFull, StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("更新包包含非法路径: " + entry.FullName);
            if (string.IsNullOrEmpty(entry.Name))
            {
                Directory.CreateDirectory(target);
                continue;
            }
            Directory.CreateDirectory(Path.GetDirectoryName(target)!);
            entry.ExtractToFile(target, true);
        }
    }

    private static string FindPackageRoot(string packageDir)
    {
        var exeName = "ReleaseNoteTool.exe";
        if (File.Exists(Path.Combine(packageDir, exeName))) return packageDir;
        var exes = Directory.GetFiles(packageDir, exeName, SearchOption.AllDirectories);
        if (exes.Length == 1) return Path.GetDirectoryName(exes[0])!;
        if (exes.Length == 0)
            throw new InvalidOperationException($"更新包中未找到 {exeName}，请确认更新包内容");
        throw new InvalidOperationException($"更新包中找到多个 {exeName}，无法确定安装目录");
    }

    /// <summary>
    /// 启动更新脚本：等待当前进程退出 → 将更新包文件覆盖到程序目录 → 启动新版本。
    /// 返回后调用方应立即关闭程序。程序目录不可写时会通过 UAC 请求管理员权限。
    /// </summary>
    public static void StartInstall(PreparedUpdate update, Action<string>? log = null)
    {
        var appDir = Path.GetFullPath(AppContext.BaseDirectory.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar));
        var appExe = Path.Combine(appDir, "ReleaseNoteTool.exe");
        if (!File.Exists(appExe))
            appExe = Environment.ProcessPath ?? appExe;
        if (!File.Exists(Path.Combine(update.PackageDir, "ReleaseNoteTool.exe")))
            throw new InvalidOperationException("更新包中缺少 ReleaseNoteTool.exe");

        Directory.CreateDirectory(AppPaths.UpdateDir);
        CleanupOldScripts();

        var stamp = DateTime.Now.ToString("yyyyMMddHHmmss");
        var scriptPath = Path.Combine(AppPaths.UpdateDir, $"apply-update-{stamp}.ps1");
        var logPath = Path.Combine(AppPaths.UpdateDir, "last-update.log");
        var script = BuildApplyScript(
            Environment.ProcessId,
            update.PackageDir,
            appDir,
            appExe,
            update.WorkDir,
            logPath,
            scriptPath);
        File.WriteAllText(scriptPath, script, new UTF8Encoding(true));

        var canWrite = CanWriteDirectory(appDir);
        log?.Invoke(canWrite
            ? $"正在应用更新 v{update.VersionText} 到 {appDir}"
            : $"程序目录不可写，将通过管理员权限应用更新 v{update.VersionText} 到 {appDir}");

        var args = $"-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File \"{scriptPath}\"";
        var psi = new ProcessStartInfo
        {
            FileName = "powershell.exe",
            Arguments = args,
            UseShellExecute = true,
            WindowStyle = ProcessWindowStyle.Hidden,
            WorkingDirectory = AppPaths.UpdateDir,
        };
        if (!canWrite) psi.Verb = "runas";

        try
        {
            Process.Start(psi);
        }
        catch (System.ComponentModel.Win32Exception ex) when (ex.NativeErrorCode == 1223)
        {
            throw new InvalidOperationException("已取消管理员权限授权，无法写入程序目录。请以管理员身份运行本程序后再更新，或手动下载更新包替换。");
        }
    }

    private static void CleanupOldScripts()
    {
        try
        {
            foreach (var file in Directory.GetFiles(AppPaths.UpdateDir, "apply-update-*.ps1"))
            {
                try { File.Delete(file); } catch { /* 忽略 */ }
            }
        }
        catch { /* 忽略 */ }
    }

    private static bool CanWriteDirectory(string dir)
    {
        try
        {
            var probe = Path.Combine(dir, ".rn_update_write_test_" + Guid.NewGuid().ToString("N"));
            File.WriteAllText(probe, "");
            File.Delete(probe);
            return true;
        }
        catch
        {
            return false;
        }
    }

    private static string PsQuote(string s) => "'" + (s ?? "").Replace("'", "''") + "'";

    private static string BuildApplyScript(int pid, string srcDir, string dstDir, string exePath, string workDir, string logPath, string scriptPath)
    {
        var sb = new StringBuilder();
        sb.AppendLine("$ErrorActionPreference = 'Stop'");
        sb.AppendLine("$pidToWait = " + pid);
        sb.AppendLine("$src = " + PsQuote(srcDir));
        sb.AppendLine("$dst = " + PsQuote(dstDir));
        sb.AppendLine("$exe = " + PsQuote(exePath));
        sb.AppendLine("$workDir = " + PsQuote(workDir));
        sb.AppendLine("$logFile = " + PsQuote(logPath));
        sb.AppendLine("$self = " + PsQuote(scriptPath));
        sb.AppendLine("try {");
        sb.AppendLine("  $deadline = (Get-Date).AddSeconds(60)");
        sb.AppendLine("  while ((Get-Process -Id $pidToWait -ErrorAction SilentlyContinue) -and ((Get-Date) -lt $deadline)) { Start-Sleep -Milliseconds 200 }");
        sb.AppendLine("  Start-Sleep -Milliseconds 300");
        sb.AppendLine("  $srcFull = [System.IO.Path]::GetFullPath($src)");
        sb.AppendLine("  Get-ChildItem -LiteralPath $srcFull -Recurse -Force | ForEach-Object {");
        sb.AppendLine("    $rel = $_.FullName.Substring($srcFull.Length).TrimStart('\\')");
        sb.AppendLine("    if ([string]::IsNullOrEmpty($rel)) { return }");
        sb.AppendLine("    $target = Join-Path $dst $rel");
        sb.AppendLine("    if ($_.PSIsContainer) {");
        sb.AppendLine("      if (-not (Test-Path -LiteralPath $target)) { New-Item -ItemType Directory -Path $target -Force | Out-Null }");
        sb.AppendLine("    } else {");
        sb.AppendLine("      $targetDir = Split-Path -Parent $target");
        sb.AppendLine("      if (-not (Test-Path -LiteralPath $targetDir)) { New-Item -ItemType Directory -Path $targetDir -Force | Out-Null }");
        sb.AppendLine("      $copied = $false");
        sb.AppendLine("      for ($try = 0; $try -lt 150; $try++) {");
        sb.AppendLine("        try {");
        sb.AppendLine("          Copy-Item -LiteralPath $_.FullName -Destination $target -Force -ErrorAction Stop");
        sb.AppendLine("          $copied = $true");
        sb.AppendLine("          break");
        sb.AppendLine("        } catch {");
        sb.AppendLine("          if ($try -eq 0) { ('RETRY ' + (Get-Date -Format o) + ' ' + $_.Exception.Message) | Out-File -FilePath $logFile -Append -Encoding utf8 }");
        sb.AppendLine("          Start-Sleep -Milliseconds 200");
        sb.AppendLine("        }");
        sb.AppendLine("      }");
        sb.AppendLine("      if (-not $copied) { throw ('无法覆盖文件（可能正被占用）: ' + $target) }");
        sb.AppendLine("    }");
        sb.AppendLine("  }");
        sb.AppendLine("  'OK ' + (Get-Date -Format o) | Out-File -FilePath $logFile -Encoding utf8");
        sb.AppendLine("  Start-Process -FilePath $exe -WorkingDirectory $dst");
        sb.AppendLine("} catch {");
        sb.AppendLine("  ('ERROR ' + (Get-Date -Format o) + ' ' + $_.Exception.Message) | Out-File -FilePath $logFile -Encoding utf8");
        sb.AppendLine("  try { if (Test-Path -LiteralPath $exe) { Start-Process -FilePath $exe -WorkingDirectory $dst } } catch {}");
        sb.AppendLine("}");
        sb.AppendLine("Start-Sleep -Milliseconds 500");
        sb.AppendLine("try { if (Test-Path -LiteralPath $workDir) { Remove-Item -LiteralPath $workDir -Recurse -Force -ErrorAction SilentlyContinue } } catch {}");
        sb.AppendLine("try { Remove-Item -LiteralPath $self -Force -ErrorAction SilentlyContinue } catch {}");
        return sb.ToString();
    }

    public static string LastUpdateLogPath => Path.Combine(AppPaths.UpdateDir, "last-update.log");

    private static string SanitizeFileName(string name)
    {
        var invalid = Path.GetInvalidFileNameChars();
        var sb = new StringBuilder();
        foreach (var ch in name ?? "")
        {
            if (Array.IndexOf(invalid, ch) >= 0) sb.Append('_');
            else sb.Append(ch);
        }
        return sb.ToString().Trim();
    }

    private static string FormatSize(long size)
        => size < 1024 ? $"{size} B" : size < 1024 * 1024 ? $"{size / 1024.0:F1} KB" : $"{size / 1024.0 / 1024.0:F2} MB";
}