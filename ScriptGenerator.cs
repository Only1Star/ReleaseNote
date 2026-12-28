using System.Text;
using System.Text.Json;

namespace ReleaseNoteTool;

/// <summary>
/// 复刻 PageReleaseNote.vue 的“浏览器控制台脚本”生成逻辑（备用方案，无需 API Key）。
/// </summary>
public static class ScriptGenerator
{
    public class Result
    {
        public string Script { get; set; } = "";
        public List<string> Errors { get; } = new();
        public string ReleaseVersion { get; set; } = "";
    }

    public static Result Generate(string appStoreVersionsDataJson, string version, ParsedReleaseNotes notes, IosConfig iosConfig,
        IReadOnlyDictionary<string, LocaleTexts>? editsByLocale = null, bool updatePromoAndDesc = true)
    {
        var result = new Result();
        JsonDocument doc;
        try
        {
            doc = JsonDocument.Parse(appStoreVersionsDataJson);
        }
        catch (JsonException ex)
        {
            result.Errors.Add("AppStoreVersionsData 不是合法的 JSON: " + ex.Message);
            return result;
        }

        using (doc)
        {
            var root = doc.RootElement;
            if (!root.TryGetProperty("data", out var data) || data.ValueKind != JsonValueKind.Object)
            {
                result.Errors.Add("AppStoreVersionsData 缺少 data 字段");
                return result;
            }
            var versionString = data.TryGetProperty("attributes", out var attrs) && attrs.TryGetProperty("versionString", out var vs)
                ? vs.GetString() ?? ""
                : "";
            if (versionString.Length == 0)
            {
                result.Errors.Add("AppStoreVersionsData 缺少 data.attributes.versionString");
                return result;
            }
            var releaseVer = AppStoreConnectClient.NormalizeVersionForCompare(versionString);
            result.ReleaseVersion = releaseVer;
            if (!AppStoreConnectClient.VersionMatches(versionString, version))
            {
                result.Errors.Add($"版本号不匹配: App Store 为 {versionString}，当前填写 {version.Trim()}");
                return result;
            }

            var localeNotes = notes.BuildLocaleNotes();
            if (!root.TryGetProperty("included", out var included) || included.ValueKind != JsonValueKind.Array)
            {
                result.Errors.Add("AppStoreVersionsData 缺少 included 字段");
                return result;
            }

            var codes = new List<string>();
            foreach (var item in included.EnumerateArray())
            {
                if (!item.TryGetProperty("id", out var idEl)) continue;
                var id = idEl.GetString() ?? "";
                if (id.Length == 0) continue;
                if (!item.TryGetProperty("attributes", out var itemAttrs) || itemAttrs.ValueKind != JsonValueKind.Object) continue;
                var locale = itemAttrs.TryGetProperty("locale", out var locEl) ? locEl.GetString() ?? "" : "";
                if (locale.Length == 0) continue;

                if (!iosConfig.TryResolveReleaseNoteLanguage(locale, localeNotes, out var language))
                    continue; // 不在 GoogleSheet Release Notes 语言范围内的多余语言：不生成脚本
                if (!localeNotes.TryGetValue(language, out var whatsNew))
                {
                    result.Errors.Add($"{language} is not find............");
                    continue;
                }
                var promo = IosConfig.DecodeConfigText(iosConfig.TitlesIpt.GetValueOrDefault(language));
                var desc = IosConfig.DecodeConfigText(iosConfig.DescriptionsIpt.GetValueOrDefault(language));
                var whatsNewText = whatsNew;
                if (editsByLocale != null && editsByLocale.TryGetValue(locale, out var edited))
                {
                    promo = edited.PromotionalText;
                    desc = edited.Description;
                    whatsNewText = edited.WhatsNew;
                }

                var attributes = updatePromoAndDesc
                    ? $"promotionalText:{JsString(promo)},description:{JsString(desc)},whatsNew:{JsString(whatsNewText)}"
                    : $"whatsNew:{JsString(whatsNewText)}";
                var code =
                    $"//{locale}[{language}]\n" +
                    "var postXHR=new XMLHttpRequest();\n" +
                    $"postXHR.open(\"PATCH\",\"https://appstoreconnect.apple.com/iris/v1/appStoreVersionLocalizations/{id}\");\n" +
                    "postXHR.setRequestHeader(\"content-type\",\"application/vnd.api+json\");\n" +
                    $"var sendData={{data:{{type:\"appStoreVersionLocalizations\",id:\"{id}\",attributes:{{{attributes}}}}}}};\n" +
                    "postXHR.send(JSON.stringify(sendData));";
                codes.Add(code);
            }
            result.Script = string.Join("\n", codes);
        }
        return result;
    }

    /// <summary>生成 JS 双引号字符串字面量（含引号）。</summary>
    public static string JsString(string value)
    {
        var sb = new StringBuilder(value.Length + 8);
        sb.Append('"');
        foreach (var ch in value)
        {
            switch (ch)
            {
                case '\\': sb.Append("\\\\"); break;
                case '"': sb.Append("\\\""); break;
                case '\r': sb.Append("\\r"); break;
                case '\n': sb.Append("\\n"); break;
                case '\t': sb.Append("\\t"); break;
                default: sb.Append(ch); break;
            }
        }
        sb.Append('"');
        return sb.ToString();
    }
}