using System.Text;

namespace ReleaseNoteTool;

public class LanguageNote
{
    public string Language { get; set; } = "";
    public string Content { get; set; } = "";
    /// <summary>AppleStoreStrings 工作表中的 Promotional Text。</summary>
    public string PromotionalText { get; set; } = "";
    /// <summary>AppleStoreStrings 工作表中的 Description。</summary>
    public string Description { get; set; } = "";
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

    /// <summary>
    /// 生成 iOS 语言标签(如 en-US / zh-CN) → Promotional Text 的映射（来自 AppleStoreStrings 工作表）。
    /// 只包含非空内容；没有填写时由调用方保留本地已有配置。
    /// </summary>
    public Dictionary<string, string> BuildLocalePromotionalTexts()
        => BuildLocaleStoreTexts(note => note.PromotionalText);

    /// <summary>
    /// 生成 iOS 语言标签(如 en-US / zh-CN) → Description 的映射（来自 AppleStoreStrings 工作表）。
    /// 只包含非空内容；没有填写时由调用方保留本地已有配置。
    /// </summary>
    public Dictionary<string, string> BuildLocaleDescriptions()
        => BuildLocaleStoreTexts(note => note.Description);

    private Dictionary<string, string> BuildLocaleStoreTexts(Func<LanguageNote, string> selector)
    {
        var result = new Dictionary<string, string>();
        foreach (var (key, tags) in AndroidLanguages)
        {
            if (!Languages.TryGetValue(key, out var note)) continue;
            var text = (selector(note) ?? "").Replace("\r\n", "\n").Replace('\r', '\n').Trim();
            if (text.Length == 0) continue;
            foreach (var tag in tags)
                result[tag] = text;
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

        if (sheets.TryGetValue(AppleStoreStringsSheet, out var titleRows) && titleRows.Count > 0)
        {
            // 表头：Language | Name | Subtitle | Promotional Text | Description | Keywords | 备注
            // 按表头名称定位列，找不到时回退到该 sheet 的固定列（0 / 3 / 4）。
            int languageCol = 0, promoCol = 3, descCol = 4;
            int headerRowIndex = 0, bestScore = -1;
            for (int r = 0; r < Math.Min(titleRows.Count, 10); r++)
            {
                int lc = -1, pc = -1, dc = -1, score = 0;
                var headerRow = titleRows[r];
                for (int c = 0; c < headerRow.Count; c++)
                {
                    var h = (headerRow[c] ?? "").Trim().ToLowerInvariant();
                    if (h.Length == 0) continue;
                    if (h == "language" || h == "语言") { lc = c; score++; }
                    else if (h == "promotional text" || h == "promotionaltext" || h == "promo text") { pc = c; score++; }
                    else if (h == "description") { dc = c; score++; }
                }
                if (score > bestScore)
                {
                    bestScore = score;
                    headerRowIndex = r;
                    if (lc >= 0) languageCol = lc;
                    if (pc >= 0) promoCol = pc;
                    if (dc >= 0) descCol = dc;
                }
                if (bestScore >= 3) break;
            }

            int storeMatched = 0;
            for (int i = headerRowIndex + 1; i < titleRows.Count; i++)
            {
                var language = (GetCell(titleRows, i, languageCol) ?? "").Trim();
                if (language.Length == 0 || language.Equals("Language", StringComparison.OrdinalIgnoreCase)) continue;
                if (!result.Languages.TryGetValue(language, out var note)) continue;

                var promo = GetCell(titleRows, i, promoCol) ?? "";
                var desc = GetCell(titleRows, i, descCol) ?? "";
                promo = promo.Replace("\r\n", "\n").Replace('\r', '\n').Trim();
                desc = desc.Replace("\r\n", "\n").Replace('\r', '\n').Trim();
                if (promo.Length > 0) note.PromotionalText = promo;
                if (desc.Length > 0) note.Description = desc;
                storeMatched++;
            }
            if (storeMatched == 0)
                result.Warnings.Add($"\"{AppleStoreStringsSheet}\" 中没有匹配到 Promotional Text / Description 数据");
        }
        else
        {
            result.Warnings.Add($"未找到 \"{AppleStoreStringsSheet}\" 工作表（不影响 ReleaseNote 解析）");
        }

        return result;
    }
}