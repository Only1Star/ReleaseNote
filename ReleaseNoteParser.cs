using System.Text;

namespace ReleaseNoteTool;

public class LanguageNote
{
    public string Language { get; set; } = "";
    public string Content { get; set; } = "";
    public string? Title { get; set; }
}

public class ReleaseNoteException : Exception
{
    public ReleaseNoteException(string message) : base(message) { }
}

public class ParsedReleaseNotes
{
    public string Version { get; set; } = "";
    public Dictionary<string, LanguageNote> Languages { get; } = new();
    public List<string> Warnings { get; } = new();

    // 与 wmtools FuncReleaseNote.js 中 androidLanguages 完全一致
    public static readonly IReadOnlyDictionary<string, string[]> AndroidLanguages = new Dictionary<string, string[]>
    {
        ["CN"] = new[] { "zh-CN" },
        ["TW"] = new[] { "zh-HK", "zh-TW" },
        ["EN"] = new[] { "en-US", "en-AU", "en-CA", "en-GB", "en-IN", "en-SG", "en-ZA" },
        ["DE"] = new[] { "de-DE" },
        ["FR"] = new[] { "fr-CA", "fr-FR" },
        ["TR"] = new[] { "tr-TR" },
        ["ES"] = new[] { "es-419", "es-ES", "es-US" },
        ["IT"] = new[] { "it-IT" },
        ["PT"] = new[] { "pt-BR", "pt-PT" },
        ["PL"] = new[] { "pl-PL" },
        ["NL"] = new[] { "nl-NL" },
        ["ID"] = new[] { "id" },
        ["RU"] = new[] { "ru-RU" },
        ["JP"] = new[] { "ja-JP" },
        ["KO"] = new[] { "ko-KR" },
        ["TH"] = new[] { "th" },
        ["DA"] = new[] { "da-DK" },
        ["SV"] = new[] { "sv-SE" },
        ["CA"] = new[] { "ca" },
        ["HR"] = new[] { "hr" },
        ["CS"] = new[] { "cs-CZ" },
        ["FI"] = new[] { "fi-FI" },
        ["EL"] = new[] { "el-GR" },
        ["HU"] = new[] { "hu-HU" },
        ["RO"] = new[] { "ro" },
        ["SK"] = new[] { "sk" },
    };

    /// <summary>生成与 wmtools ParseReleaseNote 相同的文本（Android/通用格式）。</summary>
    public string BuildGenericPreview()
    {
        var sb = new StringBuilder();
        foreach (var (key, tags) in AndroidLanguages)
        {
            if (!Languages.TryGetValue(key, out var note)) continue;
            foreach (var tag in tags)
            {
                sb.Append('<').Append(tag).Append(">\n");
                sb.Append(note.Content).Append('\n');
                sb.Append("</").Append(tag).Append(">\n");
            }
        }
        return sb.ToString();
    }

    /// <summary>
    /// 生成 iOS 语言标签(如 en-US / zh-CN) → what'sNew 文本 的映射。
    /// 归一化规则与 PageReleaseNote.vue 一致。
    /// </summary>
    public Dictionary<string, string> BuildLocaleNotes()
    {
        var result = new Dictionary<string, string>();
        foreach (var (key, tags) in AndroidLanguages)
        {
            if (!Languages.TryGetValue(key, out var note)) continue;
            var normalized = NormalizeWhatsNew(note.Content);
            foreach (var tag in tags)
            {
                result[tag] = normalized;
            }
        }
        return result;
    }

    public static string NormalizeWhatsNew(string text)
    {
        return text.Trim()
            .Replace("\r", "\n")
            .Replace("\n -", "\n-");
    }
}

public static class ReleaseNoteParser
{
    public const string ReleaseNotesSheet = "Release Notes";
    public const string AppleStoreStringsSheet = "AppleStoreStrings";

    private static string? GetCell(List<List<string?>> rows, int row, int col)
    {
        if (row < 0 || row >= rows.Count) return null;
        var r = rows[row];
        if (col < 0 || col >= r.Count) return null;
        return r[col];
    }

    public static ParsedReleaseNotes Parse(Dictionary<string, List<List<string?>>> sheets, string version)
    {
        version = (version ?? "").Trim();
        if (version.Length == 0) throw new ReleaseNoteException("请填写版本号");

        if (!sheets.TryGetValue(ReleaseNotesSheet, out var noteRows) || noteRows.Count == 0)
        {
            throw new ReleaseNoteException(
                $"ReleaseNote 中没有找到 \"{ReleaseNotesSheet}\" 工作表，实际工作表: {string.Join(", ", sheets.Keys)}");
        }

        if (noteRows.Count < 2)
            throw new ReleaseNoteException($"\"{ReleaseNotesSheet}\" 工作表没有数据行");

        var result = new ParsedReleaseNotes { Version = version };

        // 表头：从第 2 列开始是语言代码（EN / DE / CN ...）
        var header = noteRows[0];
        var languages = new Dictionary<int, string>();
        for (int i = 1; i < header.Count; i++)
        {
            var lang = (header[i] ?? "").Trim();
            if (lang.Length > 0) languages[i] = lang;
        }

        // 版本所在列：第 3 列（索引 2），与 FuncReleaseNote.js 一致
        const int VersionColumn = 2;
        int matchedRow = -1;
        for (int i = 1; i < noteRows.Count; i++)
        {
            var cell = (GetCell(noteRows, i, VersionColumn) ?? "").Trim();
            if (cell.Length == 0) continue;
            if (cell == version) { matchedRow = i; break; }
        }
        if (matchedRow < 0)
        {
            // 回退为包含匹配（原始逻辑）
            for (int i = 1; i < noteRows.Count; i++)
            {
                var cell = (GetCell(noteRows, i, VersionColumn) ?? "").Trim();
                if (cell.Length > 0 && cell.Contains(version, StringComparison.Ordinal))
                {
                    matchedRow = i;
                    break;
                }
            }
        }
        if (matchedRow < 0)
        {
            var versions = new List<string>();
            for (int i = 1; i < noteRows.Count; i++)
            {
                var cell = (GetCell(noteRows, i, VersionColumn) ?? "").Trim();
                if (cell.Length > 0 && !versions.Contains(cell)) versions.Add(cell);
            }
            throw new ReleaseNoteException(
                $"在 \"{ReleaseNotesSheet}\" 中没有找到版本 {version}。可用版本: {string.Join(", ", versions.Take(30))}");
        }

        var contentRow = noteRows[matchedRow];
        for (int i = 1; i < contentRow.Count; i++)
        {
            if (!languages.TryGetValue(i, out var language)) continue;
            var raw = contentRow[i];
            if (raw == null) continue;
            var content = raw.Trim();
            if (content.Length == 0)
            {
                result.Warnings.Add($"语言 {language} 的 ReleaseNote 为空，已跳过");
                continue;
            }
            result.Languages[language] = new LanguageNote { Language = language, Content = content };
        }

        if (result.Languages.Count == 0)
            throw new ReleaseNoteException($"版本 {version} 没有解析到任何语言的 ReleaseNote");

        if (sheets.TryGetValue(AppleStoreStringsSheet, out var titleRows))
        {
            for (int i = 1; i < titleRows.Count; i++)
            {
                var language = (GetCell(titleRows, i, 0) ?? "").Trim();
                if (language.Length == 0) continue;
                if (!result.Languages.TryGetValue(language, out var note)) continue;
                var title = GetCell(titleRows, i, 4);
                if (title != null) note.Title = title;
            }
        }
        else
        {
            result.Warnings.Add($"未找到 \"{AppleStoreStringsSheet}\" 工作表（不影响 ReleaseNote 解析）");
        }

        return result;
    }
}