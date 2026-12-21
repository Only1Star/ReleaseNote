using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace ReleaseNoteTool;

/// <summary>
/// 轻量级 .xlsx 生成器（仅依赖 BCL）：把工作表文本数据写为最小 xlsx（inlineStr 单元格），
/// 用于 Google Sheets API 备用下载路径（凭据只有 spreadsheets.readonly scope 时）。
/// 生成的 xlsx 可被本程序的 XlsxReader 正常读取。
/// </summary>
public static class XlsxWriter
{
    private static readonly XNamespace Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private static readonly XNamespace RelNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static readonly XNamespace PackageRelNs = "http://schemas.openxmlformats.org/package/2006/relationships";
    private static readonly XNamespace ContentTypesNs = "http://schemas.openxmlformats.org/package/2006/content-types";
    private static readonly Regex XlEscapeRegex = new(@"_x([0-9A-Fa-f]{4})_", RegexOptions.Compiled);

    public static void WriteFile(string path, IReadOnlyList<(string Name, List<List<string?>> Rows)> sheets)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(Path.GetFullPath(path))!);
        using var fs = new FileStream(path, FileMode.Create, FileAccess.Write, FileShare.None);
        using var zip = new ZipArchive(fs, ZipArchiveMode.Create, leaveOpen: false);
        WritePackage(zip, sheets);
    }

    public static byte[] WriteBytes(IReadOnlyList<(string Name, List<List<string?>> Rows)> sheets)
    {
        using var ms = new MemoryStream();
        using (var zip = new ZipArchive(ms, ZipArchiveMode.Create, leaveOpen: true))
        {
            WritePackage(zip, sheets);
        }
        return ms.ToArray();
    }

    private static void WritePackage(ZipArchive zip, IReadOnlyList<(string Name, List<List<string?>> Rows)> sheets)
    {
        if (sheets.Count == 0)
            throw new InvalidOperationException("没有可写入的工作表");

        // [Content_Types].xml
        var typesEl = new XElement(ContentTypesNs + "Types",
            new XElement(ContentTypesNs + "Default",
                new XAttribute("Extension", "rels"),
                new XAttribute("ContentType", "application/vnd.openxmlformats-package.relationships+xml")),
            new XElement(ContentTypesNs + "Default",
                new XAttribute("Extension", "xml"),
                new XAttribute("ContentType", "application/xml")),
            new XElement(ContentTypesNs + "Override",
                new XAttribute("PartName", "/xl/workbook.xml"),
                new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml")));
        for (int i = 0; i < sheets.Count; i++)
        {
            typesEl.Add(new XElement(ContentTypesNs + "Override",
                new XAttribute("PartName", $"/xl/worksheets/sheet{i + 1}.xml"),
                new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml")));
        }
        WriteXml(zip, "[Content_Types].xml", new XDocument(new XDeclaration("1.0", "UTF-8", "yes"), typesEl));

        // _rels/.rels
        WriteXml(zip, "_rels/.rels", new XDocument(
            new XDeclaration("1.0", "UTF-8", "yes"),
            new XElement(PackageRelNs + "Relationships",
                new XElement(PackageRelNs + "Relationship",
                    new XAttribute("Id", "rId1"),
                    new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"),
                    new XAttribute("Target", "xl/workbook.xml")))));

        // xl/workbook.xml
        var sheetsEl = new XElement(Main + "sheets");
        for (int i = 0; i < sheets.Count; i++)
        {
            sheetsEl.Add(new XElement(Main + "sheet",
                new XAttribute("name", SanitizeXmlText(sheets[i].Name ?? "")),
                new XAttribute("sheetId", i + 1),
                new XAttribute(RelNs + "id", $"rId{i + 1}")));
        }
        var workbook = new XElement(Main + "workbook",
            new XAttribute(XNamespace.Xmlns + "r", RelNs.NamespaceName),
            sheetsEl);
        WriteXml(zip, "xl/workbook.xml", new XDocument(new XDeclaration("1.0", "UTF-8", "yes"), workbook));

        // xl/_rels/workbook.xml.rels
        var relsEl = new XElement(PackageRelNs + "Relationships");
        for (int i = 0; i < sheets.Count; i++)
        {
            relsEl.Add(new XElement(PackageRelNs + "Relationship",
                new XAttribute("Id", $"rId{i + 1}"),
                new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"),
                new XAttribute("Target", $"worksheets/sheet{i + 1}.xml")));
        }
        WriteXml(zip, "xl/_rels/workbook.xml.rels", new XDocument(new XDeclaration("1.0", "UTF-8", "yes"), relsEl));

        // xl/worksheets/sheetN.xml
        for (int i = 0; i < sheets.Count; i++)
        {
            var sheetData = new XElement(Main + "sheetData");
            var rows = sheets[i].Rows ?? new List<List<string?>>();
            for (int r = 0; r < rows.Count; r++)
            {
                var row = rows[r];
                if (row == null) continue;
                var rowEl = new XElement(Main + "row", new XAttribute("r", r + 1));
                bool any = false;
                for (int c = 0; c < row.Count; c++)
                {
                    var val = row[c];
                    if (string.IsNullOrEmpty(val)) continue;
                    any = true;
                    var cellEl = new XElement(Main + "c",
                        new XAttribute("r", ColumnName(c) + (r + 1)),
                        new XAttribute("t", "inlineStr"),
                        new XElement(Main + "is",
                            new XElement(Main + "t",
                                new XAttribute(XNamespace.Xml + "space", "preserve"),
                                EncodeXlLiteral(SanitizeXmlText(val)))));
                    rowEl.Add(cellEl);
                }
                if (any) sheetData.Add(rowEl);
            }
            var worksheet = new XElement(Main + "worksheet", sheetData);
            WriteXml(zip, $"xl/worksheets/sheet{i + 1}.xml", new XDocument(new XDeclaration("1.0", "UTF-8", "yes"), worksheet));
        }
    }

    private static void WriteXml(ZipArchive zip, string path, XDocument doc)
    {
        var entry = zip.CreateEntry(path, CompressionLevel.Optimal);
        using var stream = entry.Open();
        using var writer = new StreamWriter(stream, new UTF8Encoding(false));
        writer.Write(doc.Declaration + Environment.NewLine);
        writer.Write(doc.ToString(SaveOptions.DisableFormatting));
    }

    private static string SanitizeXmlText(string s)
    {
        if (string.IsNullOrEmpty(s)) return "";
        StringBuilder? sb = null;
        for (int i = 0; i < s.Length; i++)
        {
            char ch = s[i];
            bool valid = ch == '\t' || ch == '\n' || ch == '\r' || (ch >= 0x20 && ch != 0xFFFE && ch != 0xFFFF);
            if (!valid)
            {
                if (sb == null)
                {
                    sb = new StringBuilder(s.Length);
                    sb.Append(s, 0, i);
                }
                sb.Append(' ');
            }
            else if (sb != null)
            {
                sb.Append(ch);
            }
        }
        return sb == null ? s : sb.ToString();
    }

    /// <summary>
    /// XlsxReader 会把文本里的 _xHHHH_ 解码为字符（Excel 转义规则）；
    /// 写入时对原文中的 _xHHHH_ 按 Excel 规则转义为 _x005F_xHHHH_，保证读回后与原文一致。
    /// </summary>
    private static string EncodeXlLiteral(string s)
    {
        if (s.IndexOf("_x", StringComparison.Ordinal) < 0) return s;
        return XlEscapeRegex.Replace(s, m => "_x005F" + m.Value);
    }

    private static string ColumnName(int zeroBasedIndex)
    {
        int n = zeroBasedIndex + 1;
        var chars = new List<char>();
        while (n > 0)
        {
            n--;
            chars.Add((char)('A' + (n % 26)));
            n /= 26;
        }
        chars.Reverse();
        return new string(chars.ToArray());
    }
}