namespace ReleaseNoteTool;

/// <summary>
/// 应用路径：
/// - 程序文件（exe）在 AppContext.BaseDirectory（可在 Program Files 下，只读）
/// - 所有配置/设置/下载数据都在当前用户目录 %APPDATA%\ReleaseNoteTool 下，由界面输入并保存
/// </summary>
public static class AppPaths
{
    public static string UserDataDir { get; } = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
        "ReleaseNoteTool");

    public static string ConfigDir { get; } = Path.Combine(UserDataDir, "config");
    public static string DataDir { get; } = Path.Combine(UserDataDir, "data");

    /// <summary>用户目录下保存界面输入的 Google/Sheet/iOS 文案/App Store Connect 设置。</summary>
    public static string SettingsPath { get; } = Path.Combine(ConfigDir, "settings.json");

    /// <summary>旧版本遗留在用户目录的 ReleaseNoteConfig.json，仅用于首次升级时自动导入。</summary>
    public static string LegacyUserConfigPath { get; } = Path.Combine(ConfigDir, "ReleaseNoteConfig.json");

    /// <summary>下载的 releaseNote.xlsx 默认保存位置。</summary>
    public static string DefaultXlsxPath { get; } = Path.Combine(DataDir, "releaseNote.xlsx");

    /// <summary>自动更新下载的安装包与更新脚本临时目录。</summary>
    public static string UpdateDir { get; } = Path.Combine(UserDataDir, "update");

    public static void EnsureInitialized()
    {
        Directory.CreateDirectory(ConfigDir);
        Directory.CreateDirectory(DataDir);
    }
}