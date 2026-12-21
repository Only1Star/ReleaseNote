using System.Text;
using System.Text.Json;

namespace ReleaseNoteTool;

internal static class Program
{
    [STAThread]
    private static int Main(string[] args)
    {
        var cli = args.Length > 0 && string.Equals(args[0], "--cli", StringComparison.OrdinalIgnoreCase);
        try
        {
            AppPaths.EnsureInitialized();
        }
        catch (Exception ex)
        {
            if (cli) Console.Error.WriteLine($"初始化用户数据目录失败: {ex.Message} ({AppPaths.UserDataDir})");
            else MessageBox.Show($"初始化用户数据目录失败: {ex.Message}\r\n目录: {AppPaths.UserDataDir}", "ReleaseNote 工具", MessageBoxButtons.OK, MessageBoxIcon.Error);
            return 1;
        }

        if (cli)
        {
            return RunCli(args).GetAwaiter().GetResult();
        }

        ApplicationConfiguration.Initialize();
        Application.Run(new MainForm());
        return 0;
    }

    /// <summary>
    /// 命令行模式（便于自动化/验证）：
    ///   --cli --config &lt;ReleaseNoteConfig.json&gt; [--file &lt;xlsx&gt; | --download [--xlsx &lt;path&gt;]] --version &lt;版本&gt;
    ///         [--out &lt;预览输出文件&gt;] [--print-preview] [--locales]
    /// </summary>
    private static async Task<int> RunCli(string[] args)
    {
        try { Console.OutputEncoding = Encoding.UTF8; } catch { }
        try
        {
            string? configPath = null, filePath = null, xlsxPath = null, version = null, outPath = null;
            bool download = false, printPreview = false, printLocales = false, ascCheck = false;
            bool checkUpdate = false, downloadUpdate = false;
            string? manifestUrl = null;
            string? issuer = null, keyId = null, keyPath = null, appId = null, bundleId = null, versionId = null, scriptJson = null;
            for (int i = 1; i < args.Length; i++)
            {
                string Next() => i + 1 < args.Length ? args[++i] : throw new ArgumentException($"参数 {args[i]} 缺少值");
                switch (args[i])
                {
                    case "--config": configPath = Next(); break;
                    case "--file": filePath = Next(); break;
                    case "--xlsx": xlsxPath = Next(); break;
                    case "--version": version = Next(); break;
                    case "--out": outPath = Next(); break;
                    case "--download": download = true; break;
                    case "--print-preview": printPreview = true; break;
                    case "--locales": printLocales = true; break;
                    case "--asc-check": ascCheck = true; break;
                    case "--issuer": issuer = Next(); break;
                    case "--key-id": keyId = Next(); break;
                    case "--key": keyPath = Next(); break;
                    case "--app-id": appId = Next(); break;
                    case "--bundle-id": bundleId = Next(); break;
                    case "--version-id": versionId = Next(); break;
                    case "--script-json": scriptJson = Next(); break;
                    case "--check-update": checkUpdate = true; break;
                    case "--download-update": downloadUpdate = true; checkUpdate = true; break;
                    case "--manifest-url": manifestUrl = Next(); break;
                    default: throw new ArgumentException("未知参数: " + args[i]);
                }
            }
            if (checkUpdate)
            {
                var url = manifestUrl;
                if (string.IsNullOrWhiteSpace(url) && File.Exists(AppPaths.SettingsPath))
                {
                    try
                    {
                        var s = SettingsStorage.Load(AppPaths.SettingsPath);
                        url = s.UpdateManifestUrl;
                    }
                    catch { /* 忽略 */ }
                }
                if (string.IsNullOrWhiteSpace(url))
                    throw new ArgumentException("缺少 --manifest-url（或先在界面“配置”页签保存更新清单 URL）");
                Console.WriteLine($"当前版本: v{UpdateService.CurrentVersionText}");
                var info = await UpdateService.CheckForUpdateAsync(url);
                if (info == null)
                {
                    Console.WriteLine("已是最新版本");
                    return 0;
                }
                Console.WriteLine($"发现新版本: v{info.VersionText}");
                Console.WriteLine($"更新包: {info.Url}");
                if (!string.IsNullOrWhiteSpace(info.Notes)) Console.WriteLine("更新说明: " + info.Notes);
                if (downloadUpdate)
                {
                    var prepared = await UpdateService.DownloadAndPrepareAsync(info, m => Console.Error.WriteLine(m));
                    Console.WriteLine("更新包已下载并准备完成: " + prepared.PackageDir);
                }
                return 0;
            }
            if (ascCheck)
            {
                if (string.IsNullOrWhiteSpace(version)) throw new ArgumentException("缺少 --version");
                var client = new AppStoreConnectClient(new AscSettings
                {
                    IssuerId = issuer ?? "",
                    KeyId = keyId ?? "",
                    PrivateKeyPath = keyPath ?? "",
                    AppId = appId ?? "",
                    BundleId = bundleId ?? "",
                    AppStoreVersionId = versionId ?? "",
                });
                var info = !string.IsNullOrWhiteSpace(versionId)
                    ? await client.GetVersionByIdAsync(versionId)
                    : await client.FindVersionAsync(version);
                Console.WriteLine($"版本 ID={info.Id} versionString={info.VersionString} state={info.State}");
                foreach (var l in info.Localizations)
                    Console.WriteLine($"  本地化 {l.Locale}: {l.Id}");
                return 0;
            }
            if (string.IsNullOrWhiteSpace(version)) throw new ArgumentException("缺少 --version");
            ReleaseNoteConfig config;
            if (configPath != null)
            {
                config = ReleaseNoteConfig.Load(configPath);
            }
            else
            {
                if (!File.Exists(AppPaths.SettingsPath))
                    throw new InvalidOperationException($"未指定 --config，且未找到用户配置: {AppPaths.SettingsPath}（请先启动界面在“配置”页签填写并保存）");
                var s = SettingsStorage.Load(AppPaths.SettingsPath);
                var sid = SheetIdHelper.Extract(s.ReleaseNoteId);
                bool useOAuth = !string.IsNullOrWhiteSpace(s.GoogleClientId)
                                && !string.IsNullOrWhiteSpace(s.GoogleClientSecret)
                                && !string.IsNullOrWhiteSpace(s.GoogleRefreshToken);
                bool useServiceAccount = !useOAuth && !string.IsNullOrWhiteSpace(s.GoogleClientEmail)
                                         && !string.IsNullOrWhiteSpace(s.GooglePrivateKey);
                if (string.IsNullOrWhiteSpace(sid) || (!useOAuth && !useServiceAccount))
                    throw new InvalidOperationException("用户配置中缺少 GoogleSheet 或 Google 凭据信息，请先在界面“配置”页签填写并保存");
                config = new ReleaseNoteConfig
                {
                    ReleaseNoteId = sid,
                    Auth = useOAuth
                        ? new GoogleServiceAccount
                        {
                            Type = "authorized_user",
                            ClientId = s.GoogleClientId,
                            ClientSecret = s.GoogleClientSecret,
                            RefreshToken = s.GoogleRefreshToken,
                            TokenUri = GoogleFixed.TokenUri,
                        }
                        : new GoogleServiceAccount
                        {
                            Type = "service_account",
                            ClientEmail = s.GoogleClientEmail,
                            PrivateKey = s.GooglePrivateKey,
                            TokenUri = GoogleFixed.TokenUri,
                        },
                    IosConfig = s.IosConfig ?? new IosConfig(),
                };
            }

            if (filePath == null && download)
            {
                xlsxPath ??= AppPaths.DefaultXlsxPath;
                await GoogleDriveClient.DownloadXlsxAsync(config.Auth, config.ReleaseNoteId, xlsxPath, m => Console.Error.WriteLine(m));
                filePath = xlsxPath;
            }
            else if (filePath == null)
            {
                filePath = xlsxPath ?? AppPaths.DefaultXlsxPath;
            }

            if (!File.Exists(filePath)) throw new FileNotFoundException("找不到 xlsx 文件: " + filePath);
            var sheets = XlsxReader.ReadFile(filePath);
            Console.WriteLine($"工作表: {string.Join(", ", sheets.Keys)}");
            var notes = ReleaseNoteParser.Parse(sheets, version);
            foreach (var w in notes.Warnings) Console.WriteLine("警告: " + w);
            Console.WriteLine($"版本 {version}: {notes.Languages.Count} 种语言 -> {string.Join(", ", notes.Languages.Keys)}");
            var preview = notes.BuildGenericPreview();
            var localeNotes = notes.BuildLocaleNotes();
            Console.WriteLine($"iOS 语言标签 {localeNotes.Count} 个 -> {string.Join(", ", localeNotes.Keys)}");
            if (printLocales)
            {
                foreach (var (k, v) in localeNotes)
                    Console.WriteLine($"[{k}] {v.Replace("\r", "\\r").Replace("\n", "\\n")}");
            }
            if (outPath != null)
            {
                Directory.CreateDirectory(Path.GetDirectoryName(Path.GetFullPath(outPath))!);
                await File.WriteAllTextAsync(outPath, preview, new UTF8Encoding(false));
                Console.WriteLine("已写入预览: " + outPath);
            }
            if (printPreview) Console.WriteLine(preview);
            if (scriptJson != null)
            {
                var script = ScriptGenerator.Generate(File.ReadAllText(scriptJson), version, notes, config.IosConfig);
                if (script.Errors.Count > 0)
                {
                    Console.Error.WriteLine("脚本生成错误: " + string.Join("; ", script.Errors));
                    return 1;
                }
                Console.WriteLine($"--- 脚本开始 ({script.Script.Length} 字符) ---");
                Console.WriteLine(script.Script);
                Console.WriteLine("--- 脚本结束 ---");
            }
            return 0;
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("错误: " + ex.Message);
            return 1;
        }
    }
}