using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.Json;

namespace ReleaseNoteTool;

/// <summary>
/// 使用 Windows DPAPI（CurrentUser 范围）加解密 settings.json 中的凭据字段。
/// 密文只能由保存它的当前 Windows 用户在本机解密；复制到其他用户或电脑后需重新输入凭据。
/// </summary>
public static class DpapiProtector
{
    public const string Prefix = "dpapi:1:";

    private const int CRYPTPROTECT_UI_FORBIDDEN = 0x1;
    private static readonly byte[] Entropy = Encoding.UTF8.GetBytes("ReleaseNoteTool.Settings.v1");

    [StructLayout(LayoutKind.Sequential)]
    private struct DATA_BLOB
    {
        public int cbData;
        public IntPtr pbData;
    }

    [DllImport("crypt32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool CryptProtectData(
        ref DATA_BLOB pDataIn,
        IntPtr szDataDescr,
        ref DATA_BLOB pOptionalEntropy,
        IntPtr pvReserved,
        IntPtr pPromptStruct,
        int dwFlags,
        out DATA_BLOB pDataOut);

    [DllImport("crypt32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool CryptUnprotectData(
        ref DATA_BLOB pDataIn,
        out IntPtr ppszDataDescr,
        ref DATA_BLOB pOptionalEntropy,
        IntPtr pvReserved,
        IntPtr pPromptStruct,
        int dwFlags,
        out DATA_BLOB pDataOut);

    [DllImport("kernel32.dll")]
    private static extern IntPtr LocalFree(IntPtr hMem);

    public static bool IsProtected(string? value) =>
        !string.IsNullOrEmpty(value) && value.StartsWith(Prefix, StringComparison.Ordinal);

    /// <summary>加密明文；空值或已加密的值原样返回。</summary>
    public static string Protect(string? plainText)
    {
        if (string.IsNullOrEmpty(plainText)) return "";
        if (IsProtected(plainText)) return plainText;

        var plainBytes = Encoding.UTF8.GetBytes(plainText);
        try
        {
            var protectedBytes = Transform(plainBytes, protect: true);
            return Prefix + Convert.ToBase64String(protectedBytes);
        }
        finally
        {
            Array.Clear(plainBytes, 0, plainBytes.Length);
        }
    }

    /// <summary>解密；空值或非密文（兼容旧版明文）原样返回。</summary>
    public static string Unprotect(string? value)
    {
        if (string.IsNullOrEmpty(value)) return "";
        if (!IsProtected(value)) return value;

        var protectedBytes = Convert.FromBase64String(value.Substring(Prefix.Length));
        var plainBytes = Transform(protectedBytes, protect: false);
        try
        {
            return Encoding.UTF8.GetString(plainBytes);
        }
        finally
        {
            Array.Clear(plainBytes, 0, plainBytes.Length);
        }
    }

    private static byte[] Transform(byte[] input, bool protect)
    {
        var inBlob = new DATA_BLOB();
        var entropyBlob = new DATA_BLOB();
        var outBlob = new DATA_BLOB();
        try
        {
            inBlob.cbData = input.Length;
            inBlob.pbData = Marshal.AllocHGlobal(input.Length);
            Marshal.Copy(input, 0, inBlob.pbData, input.Length);

            entropyBlob.cbData = Entropy.Length;
            entropyBlob.pbData = Marshal.AllocHGlobal(Entropy.Length);
            Marshal.Copy(Entropy, 0, entropyBlob.pbData, Entropy.Length);

            bool ok;
            IntPtr description = IntPtr.Zero;
            try
            {
                ok = protect
                    ? CryptProtectData(ref inBlob, IntPtr.Zero, ref entropyBlob, IntPtr.Zero, IntPtr.Zero,
                        CRYPTPROTECT_UI_FORBIDDEN, out outBlob)
                    : CryptUnprotectData(ref inBlob, out description, ref entropyBlob, IntPtr.Zero, IntPtr.Zero,
                        CRYPTPROTECT_UI_FORBIDDEN, out outBlob);
            }
            finally
            {
                if (description != IntPtr.Zero) LocalFree(description);
            }

            if (!ok)
            {
                int err = Marshal.GetLastWin32Error();
                throw new Win32Exception(err, (protect ? "DPAPI 加密失败: " : "DPAPI 解密失败: ") + new Win32Exception(err).Message);
            }

            var result = new byte[outBlob.cbData];
            if (outBlob.cbData > 0) Marshal.Copy(outBlob.pbData, result, 0, outBlob.cbData);
            return result;
        }
        finally
        {
            if (outBlob.pbData != IntPtr.Zero) LocalFree(outBlob.pbData);
            if (inBlob.pbData != IntPtr.Zero) Marshal.FreeHGlobal(inBlob.pbData);
            if (entropyBlob.pbData != IntPtr.Zero) Marshal.FreeHGlobal(entropyBlob.pbData);
        }
    }
}

/// <summary>
/// settings.json 读写：凭据字段（OAuth client_id / client_secret / refresh_token）
/// 落盘前用 DPAPI 加密；读取时自动解密，并兼容旧版明文文件（自动迁移为加密保存）。
/// </summary>
public static class SettingsStorage
{
    private static readonly JsonSerializerOptions ReadOptions = new()
    {
        PropertyNameCaseInsensitive = true,
        ReadCommentHandling = JsonCommentHandling.Skip,
        AllowTrailingCommas = true,
    };

    private static readonly JsonSerializerOptions WriteOptions = new()
    {
        WriteIndented = true,
    };

    public static AscSettings Load(string path)
    {
        var json = File.ReadAllText(path);
        var settings = JsonSerializer.Deserialize<AscSettings>(json, ReadOptions) ?? new AscSettings();

        bool needsMigration = false;
        settings.GoogleClientId = DecryptField(settings.GoogleClientId, nameof(AscSettings.GoogleClientId), ref needsMigration);
        settings.GoogleClientSecret = DecryptField(settings.GoogleClientSecret, nameof(AscSettings.GoogleClientSecret), ref needsMigration);
        settings.GoogleRefreshToken = DecryptField(settings.GoogleRefreshToken, nameof(AscSettings.GoogleRefreshToken), ref needsMigration);

        if (MigrateSettings(json, settings))
            needsMigration = true;

        if (needsMigration)
        {
            try { Save(path, settings); }
            catch { /* 迁移失败不阻止本次使用，下次保存时会再次写入加密格式 */ }
        }
        return settings;
    }

    /// <summary>
    /// 兼容旧版 settings.json：旧版只有单个 ReleaseNoteId + iosConfig，迁移为按 GoogleSheet ID 区分的多套配置。
    /// 同时规范化 GoogleSheet ID/链接并确保当前选中配置有效。
    /// </summary>
    private static bool MigrateSettings(string json, AscSettings settings)
    {
        bool changed = false;
        settings.SheetProfiles ??= new List<SheetProfile>();
        foreach (var profile in settings.SheetProfiles)
        {
            if (profile.IosConfig == null)
            {
                profile.IosConfig = new IosConfig();
                changed = true;
            }
            var normalized = SheetIdHelper.Extract(profile.ReleaseNoteId);
            if (!string.Equals(normalized, profile.ReleaseNoteId, StringComparison.Ordinal))
            {
                profile.ReleaseNoteId = normalized;
                changed = true;
            }
        }

        if (settings.SheetProfiles.Count == 0)
        {
            try
            {
                using var doc = JsonDocument.Parse(json);
                if (doc.RootElement.ValueKind == JsonValueKind.Object)
                {
                    string legacyId = "";
                    IosConfig? legacyIos = null;
                    foreach (var prop in doc.RootElement.EnumerateObject())
                    {
                        if (string.Equals(prop.Name, "ReleaseNoteId", StringComparison.OrdinalIgnoreCase) &&
                            prop.Value.ValueKind == JsonValueKind.String)
                        {
                            legacyId = SheetIdHelper.Extract(prop.Value.GetString());
                        }
                        else if (string.Equals(prop.Name, "IosConfig", StringComparison.OrdinalIgnoreCase) &&
                                 prop.Value.ValueKind == JsonValueKind.Object)
                        {
                            legacyIos = JsonSerializer.Deserialize<IosConfig>(prop.Value.GetRawText(), ReadOptions);
                        }
                    }
                    if (legacyId.Length > 0 || (legacyIos != null &&
                        (legacyIos.LocalNamesIpt.Count > 0 || legacyIos.TitlesIpt.Count > 0 || legacyIos.DescriptionsIpt.Count > 0)))
                    {
                        settings.SheetProfiles.Add(new SheetProfile
                        {
                            ReleaseNoteId = legacyId,
                            IosConfig = legacyIos ?? new IosConfig(),
                        });
                        if (string.IsNullOrWhiteSpace(settings.ActiveSheetId))
                            settings.ActiveSheetId = legacyId;
                        changed = true;
                    }
                }
            }
            catch (JsonException)
            {
                // JSON 已由上面的反序列化校验，忽略迁移解析问题
            }
        }

        if (settings.SheetProfiles.Count > 0)
        {
            var active = SheetIdHelper.Extract(settings.ActiveSheetId);
            var match = settings.SheetProfiles.FirstOrDefault(p =>
                string.Equals(p.ReleaseNoteId, active, StringComparison.OrdinalIgnoreCase));
            if (match == null)
            {
                match = settings.SheetProfiles[0];
                settings.ActiveSheetId = match.ReleaseNoteId;
                changed = true;
            }
            else if (!string.Equals(active, settings.ActiveSheetId, StringComparison.Ordinal))
            {
                settings.ActiveSheetId = match.ReleaseNoteId;
                changed = true;
            }
        }
        else if (!string.IsNullOrEmpty(settings.ActiveSheetId))
        {
            settings.ActiveSheetId = "";
            changed = true;
        }
        return changed;
    }

    private static string DecryptField(string? value, string fieldName, ref bool needsMigration)
    {
        if (string.IsNullOrEmpty(value)) return "";
        if (!DpapiProtector.IsProtected(value))
        {
            needsMigration = true;
            return value;
        }
        try
        {
            return DpapiProtector.Unprotect(value);
        }
        catch (Exception ex)
        {
            throw new InvalidOperationException(
                $"settings.json 字段 {fieldName} 的 DPAPI 解密失败。加密凭据只能由保存它的当前 Windows 用户在本机解密，" +
                "请在“配置”页签重新填写凭据并保存。", ex);
        }
    }

    public static void Save(string path, AscSettings settings)
    {
        // 克隆一份再加密，避免修改调用方内存中的明文设置
        var copy = JsonSerializer.Deserialize<AscSettings>(
            JsonSerializer.Serialize(settings, ReadOptions), ReadOptions) ?? new AscSettings();
        copy.GoogleClientId = DpapiProtector.Protect(copy.GoogleClientId);
        copy.GoogleClientSecret = DpapiProtector.Protect(copy.GoogleClientSecret);
        copy.GoogleRefreshToken = DpapiProtector.Protect(copy.GoogleRefreshToken);

        var dir = Path.GetDirectoryName(path);
        if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);

        var tmpPath = path + ".tmp";
        try
        {
            File.WriteAllText(tmpPath, JsonSerializer.Serialize(copy, WriteOptions), new UTF8Encoding(false));
            File.Move(tmpPath, path, overwrite: true);
        }
        finally
        {
            try { if (File.Exists(tmpPath)) File.Delete(tmpPath); } catch { /* 忽略清理失败 */ }
        }
    }
}