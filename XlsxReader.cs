using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace ReleaseNoteTool;

/// <summary>
/// 轻量级 .xlsx 读取器（仅依赖 BCL）：读取工作簿中每个工作表的单元格文本。
/// 支持 sharedStrings / inlineStr / 数字 / 布尔 / 稀疏单元格。
/// </summary>
public static class XlsxReader
{
    private static readonly XNamespace Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private static readonly XNamespace RelNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static readonly Regex XlEscapeRegex = new(@"_x([0-9A-Fa-f]{4})_", RegexOptions.Compiled);

    public static Dictionary<string, List<List<string?>>> ReadFile(string path)
        => Read(File.ReadAllBytes(path));

    public static Dictionary<string, List<List<string?>>> Read(byte[] data)
    {
        using var zip = new ZipArchive(new MemoryStream(data), ZipArchiveMode.Read, leaveOpen: false);
        var workbookEntry = GetEntry(zip, "xl/workbook.xml")
            ?? throw new InvalidDataException("xlsx 中缺少 xl/workbook.xml");
        var relsEntry = GetEntry(zip, "xl/_rels/workbook.xml.rels")
            ?? throw new InvalidDataException("xlsx 中缺少 xl/_rels/workbook.xml.rels");

        var sharedStrings = ReadSharedStrings(zip);
        var rels = ReadRels(relsEntry);

        var result = new Dictionary<string, List<List<string?>>>();
        var workbookDoc = LoadXml(workbookEntry);
        foreach (var sheetEl in workbookDoc.Descendants(Main + "sheet"))
        {
            var name = (string?)sheetEl.Attribute("name") ?? "";
            var rid = (string?)sheetEl.Attribute(RelNs + "id") ?? "";
            if (!rels.TryGetValue(rid, out var target)) continue;
            var entryPath = NormalizeZipPath("xl/", target);
            var entry = GetEntry(zip, entryPath);
            if (entry == null) continue;
            result[name] = ReadSheet(entry, sharedStrings);
        }
        return result;
    }

    private static ZipArchiveEntry? GetEntry(ZipArchive zip, string path)
    {
        var normalized = path.Replace('\\', '/').TrimStart('/');
        return zip.GetEntry(normalized)
               ?? zip.Entries.FirstOrDefault(e => string.Equals(e.FullName.Replace('\\', '/'), normalized, StringComparison.OrdinalIgnoreCase));
    }

    private static string NormalizeZipPath(string baseDir, string target)
    {
        target = target.Replace('\\', '/');
        if (target.StartsWith('/')) return target.TrimStart('/');
        if (target.StartsWith("xl/", StringComparison.OrdinalIgnoreCase)) return target;
        var parts = new List<string>();
        foreach (var seg in (baseDir + target).Split('/'))
        {
            if (seg == "" || seg == ".") continue;
            if (seg == "..")
            {
                if (parts.Count > 0) parts.RemoveAt(parts.Count - 1);
            }
            else parts.Add(seg);
        }
        return string.Join("/", parts);
    }

    private static XDocument LoadXml(ZipArchiveEntry entry)
    {
        using var stream = entry.Open();
        using var reader = new StreamReader(stream, Encoding.UTF8, detectEncodingFromByteOrderMarks: true);
        return XDocument.Load(reader, LoadOptions.PreserveWhitespace);
    }

    private static Dictionary<string, string> ReadRels(ZipArchiveEntry entry)
    {
        var map = new Dictionary<string, string>();
        var doc = LoadXml(entry);
        foreach (var rel in doc.Descendants().Where(e => e.Name.LocalName == "Relationship"))
        {
            var id = (string?)rel.Attribute("Id");
            var target = (string?)rel.Attribute("Target");
            if (!string.IsNullOrEmpty(id) && !string.IsNullOrEmpty(target))
                map[id] = target;
        }
        return map;
    }

    private static List<string> ReadSharedStrings(ZipArchive zip)
    {
        var list = new List<string>();
        var entry = GetEntry(zip, "xl/sharedStrings.xml");
        if (entry == null) return list;
        var doc = LoadXml(entry);
        foreach (var si in doc.Descendants(Main + "si"))
        {
            list.Add(ExtractRichText(si));
        }
        return list;
    }

    private static string ExtractRichText(XElement container)
    {
        var sb = new StringBuilder();
        foreach (var t in container.Descendants(Main + "t"))
        {
            // 跳过注音(rPh)中的文本
            if (t.Ancestors(Main + "rPh").Any()) continue;
            sb.Append(t.Value);
        }
        return DecodeXlString(sb.ToString());
    }

    private static string DecodeXlString(string value)
    {
        if (value.IndexOf("_x", StringComparison.Ordinal) < 0) return value;
        return XlEscapeRegex.Replace(value, m =>
        {
            var code = Convert.ToInt32(m.Groups[1].Value, 16);
            return ((char)code).ToString();
        });
    }

    private static List<List<string?>> ReadSheet(ZipArchiveEntry entry, List<string> sharedStrings)
    {
        var rows = new List<List<string?>>();
        var doc = LoadXml(entry);
        var sheetData = doc.Descendants(Main + "sheetData").FirstOrDefault();
        if (sheetData == null) return rows;

        int nextRowIndex = 0;
        foreach (var rowEl in sheetData.Elements(Main + "row"))
        {
            int rowIndex;
            var rAttr = (string?)rowEl.Attribute("r");
            if (int.TryParse(rAttr, out var parsedRow) && parsedRow >= 1)
                rowIndex = parsedRow - 1;
            else
                rowIndex = nextRowIndex;
            nextRowIndex = rowIndex + 1;

            while (rows.Count <= rowIndex) rows.Add(new List<string?>());
            var row = rows[rowIndex];

            int nextCol = 0;
            foreach (var cEl in rowEl.Elements(Main + "c"))
            {
                var cellRef = (string?)cEl.Attribute("r");
                int col;
                if (!string.IsNullOrEmpty(cellRef))
                {
                    col = ColumnIndexFromRef(cellRef);
                    nextCol = col + 1;
                }
                else
                {
                    col = nextCol++;
                }
                while (row.Count <= col) row.Add(null);

                var type = (string?)cEl.Attribute("t") ?? "";
                string? value;
                switch (type)
                {
                    case "s":
                    {
                        var v = cEl.Element(Main + "v")?.Value;
                        if (int.TryParse(v, out var idx) && idx >= 0 && idx < sharedStrings.Count)
                            value = sharedStrings[idx];
                        else
                            value = v;
                        break;
                    }
                    case "inlineStr":
                    {
                        var isEl = cEl.Element(Main + "is");
                        value = isEl != null ? ExtractRichText(isEl) : cEl.Element(Main + "v")?.Value;
                        break;
                    }
                    case "b":
                    {
                        var v = cEl.Element(Main + "v")?.Value;
                        value = v == "1" ? "TRUE" : "FALSE";
                        break;
                    }
                    default:
                    {
                        var v = cEl.Element(Main + "v")?.Value;
                        value = v == null ? null : DecodeXlString(v);
                        break;
                    }
                }
                row[col] = value;
            }
        }
        return rows;
    }

    private static int ColumnIndexFromRef(string cellRef)
    {
        int col = 0;
        foreach (var ch in cellRef)
        {
            if (ch >= 'A' && ch <= 'Z') col = col * 26 + (ch - 'A' + 1);
            else if (ch >= 'a' && ch <= 'z') col = col * 26 + (ch - 'a' + 1);
            else break;
        }
        return Math.Max(0, col - 1);
    }
}