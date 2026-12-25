using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;

namespace ExcelDoctor.Core;

public static class OoxmlUtils
{
    public static readonly XNamespace NsMain = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    public static readonly XNamespace NsRelDoc = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    public static readonly XNamespace NsRelPkg = "http://schemas.openxmlformats.org/package/2006/relationships";
    public static readonly XNamespace NsCt = "http://schemas.openxmlformats.org/package/2006/content-types";
    public static readonly XNamespace NsXdr = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";

    public const long PhantomEmuThreshold = 19050; // ~2px

    private static readonly Regex CellRefRegex = new(@"^([A-Za-z]+)(\d+)$", RegexOptions.Compiled);
    private static readonly Regex RangeRefRegex = new(@"^([A-Za-z]+)(\d+)(?::([A-Za-z]+)(\d+))?$", RegexOptions.Compiled);

    public static string FormatSize(long bytes)
    {
        if (bytes < 0) return "-" + FormatSize(-bytes);
        if (bytes < 1024) return $"{bytes} B";
        double val = bytes;
        string[] units = { "KB", "MB", "GB", "TB" };
        foreach (var u in units)
        {
            val /= 1024.0;
            if (val < 1024.0 || u == "TB")
                return $"{val:0.00} {u}";
        }
        return $"{bytes} B";
    }

    public static int ColToIndex(string colStr)
    {
        int res = 0;
        foreach (char c in colStr)
        {
            char up = char.ToUpperInvariant(c);
            res = res * 26 + (up - 'A' + 1);
        }
        return res;
    }

    public static string IndexToCol(int idx)
    {
        if (idx <= 0) return "A";
        var sb = new StringBuilder(4);
        while (idx > 0)
        {
            idx--;
            sb.Insert(0, (char)('A' + (idx % 26)));
            idx /= 26;
        }
        return sb.ToString();
    }

    public static bool TryParseCellRef(string? cellRef, out int row, out int col)
    {
        row = 0;
        col = 0;
        if (string.IsNullOrWhiteSpace(cellRef)) return false;
        var m = CellRefRegex.Match(cellRef.Trim());
        if (!m.Success) return false;
        col = ColToIndex(m.Groups[1].Value);
        return int.TryParse(m.Groups[2].Value, out row);
    }

    public static bool TryParseRangeRef(string? rangeRef, out int r1, out int c1, out int r2, out int c2)
    {
        r1 = c1 = r2 = c2 = 0;
        if (string.IsNullOrWhiteSpace(rangeRef)) return false;
        var cleaned = rangeRef.Trim().Replace("$", "");
        var m = RangeRefRegex.Match(cleaned);
        if (!m.Success) return false;
        c1 = ColToIndex(m.Groups[1].Value);
        if (!int.TryParse(m.Groups[2].Value, out r1)) return false;
        if (m.Groups[3].Success && m.Groups[4].Success)
        {
            c2 = ColToIndex(m.Groups[3].Value);
            if (!int.TryParse(m.Groups[4].Value, out r2)) return false;
        }
        else
        {
            r2 = r1;
            c2 = c1;
        }
        if (r1 > r2) (r1, r2) = (r2, r1);
        if (c1 > c2) (c1, c2) = (c2, c1);
        return true;
    }

    public static string GetRelsPath(string partPath)
    {
        if (string.IsNullOrEmpty(partPath)) return "_rels/.rels";
        string norm = partPath.Replace('\\', '/').TrimStart('/');
        int slash = norm.LastIndexOf('/');
        if (slash < 0) return $"_rels/{norm}.rels";
        string dir = norm[..slash];
        string file = norm[(slash + 1)..];
        return $"{dir}/_rels/{file}.rels";
    }

    public static string RelsPathToSource(string relsPath)
    {
        string norm = relsPath.Replace('\\', '/').TrimStart('/');
        if (norm.Equals("_rels/.rels", StringComparison.OrdinalIgnoreCase)) return "";
        int idx = norm.LastIndexOf("/_rels/", StringComparison.OrdinalIgnoreCase);
        if (idx < 0)
        {
            if (norm.StartsWith("_rels/", StringComparison.OrdinalIgnoreCase))
            {
                string f = norm[6..];
                return f.EndsWith(".rels", StringComparison.OrdinalIgnoreCase) ? f[..^5] : f;
            }
            return "";
        }
        string parentDir = norm[..idx];
        string file = norm[(idx + 7)..];
        if (file.EndsWith(".rels", StringComparison.OrdinalIgnoreCase))
            file = file[..^5];
        return string.IsNullOrEmpty(parentDir) ? file : $"{parentDir}/{file}";
    }

    public static string ResolveRelTarget(string sourcePart, string target)
    {
        string t = target.Replace('\\', '/');
        if (t.StartsWith('/')) return t.TrimStart('/');
        string srcNorm = sourcePart.Replace('\\', '/').TrimStart('/');
        int slash = srcNorm.LastIndexOf('/');
        string srcDir = slash >= 0 ? srcNorm[..slash] : "";

        var stack = new List<string>();
        if (!string.IsNullOrEmpty(srcDir))
        {
            foreach (var seg in srcDir.Split('/', StringSplitOptions.RemoveEmptyEntries))
                stack.Add(seg);
        }
        foreach (var seg in t.Split('/', StringSplitOptions.RemoveEmptyEntries))
        {
            if (seg == ".") continue;
            if (seg == "..")
            {
                if (stack.Count > 0) stack.RemoveAt(stack.Count - 1);
            }
            else
            {
                stack.Add(seg);
            }
        }
        return string.Join('/', stack);
    }

    public static string MakeRelativeTarget(string sourcePart, string targetPart)
    {
        string srcNorm = sourcePart.Replace('\\', '/').TrimStart('/');
        string dstNorm = targetPart.Replace('\\', '/').TrimStart('/');
        int slash = srcNorm.LastIndexOf('/');
        string srcDir = slash >= 0 ? srcNorm[..slash] : "";
        if (string.IsNullOrEmpty(srcDir)) return dstNorm;

        var srcSegs = srcDir.Split('/', StringSplitOptions.RemoveEmptyEntries);
        var dstSegs = dstNorm.Split('/', StringSplitOptions.RemoveEmptyEntries);
        int common = 0;
        while (common < srcSegs.Length && common < dstSegs.Length &&
               srcSegs[common].Equals(dstSegs[common], StringComparison.OrdinalIgnoreCase))
        {
            common++;
        }

        var rel = new List<string>();
        for (int i = common; i < srcSegs.Length; i++) rel.Add("..");
        for (int i = common; i < dstSegs.Length; i++) rel.Add(dstSegs[i]);
        return string.Join('/', rel);
    }

    public static XDocument ParseXml(byte[] data)
    {
        using var ms = new MemoryStream(data, writable: false);
        var settings = new XmlReaderSettings
        {
            DtdProcessing = DtdProcessing.Ignore,
            IgnoreWhitespace = false,
            CheckCharacters = false
        };
        using var reader = XmlReader.Create(ms, settings);
        return XDocument.Load(reader, LoadOptions.PreserveWhitespace);
    }

    public static byte[] SerializeXml(XDocument doc)
    {
        using var ms = new MemoryStream();
        var settings = new XmlWriterSettings
        {
            Encoding = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false),
            Indent = false,
            OmitXmlDeclaration = false,
            CheckCharacters = false
        };
        using (var writer = XmlWriter.Create(ms, settings))
        {
            doc.Save(writer);
        }
        return ms.ToArray();
    }

    public static Dictionary<string, (string Type, string Target, string? TargetMode)> ParseRels(byte[] data)
    {
        var result = new Dictionary<string, (string, string, string?)>(StringComparer.Ordinal);
        var doc = ParseXml(data);
        if (doc.Root == null) return result;
        foreach (var el in doc.Root.Elements())
        {
            if (el.Name.LocalName != "Relationship") continue;
            string id = (string?)el.Attribute("Id") ?? "";
            string type = (string?)el.Attribute("Type") ?? "";
            string target = (string?)el.Attribute("Target") ?? "";
            string? mode = (string?)el.Attribute("TargetMode");
            if (!string.IsNullOrEmpty(id))
                result[id] = (type, target, mode);
        }
        return result;
    }

    public static bool IsChartGraphicFrame(XElement el)
    {
        foreach (var desc in el.Descendants())
        {
            if (desc.Name.LocalName == "graphicData")
            {
                string uri = (string?)desc.Attribute("uri") ?? "";
                if (uri.Contains("chart", StringComparison.OrdinalIgnoreCase))
                    return true;
            }
        }
        return false;
    }

    public static bool IsAnchorPhantom(XElement anchor)
    {
        foreach (var ch in anchor.Elements())
        {
            if (ch.Name.LocalName == "graphicFrame" && IsChartGraphicFrame(ch))
                return false;
        }

        foreach (var desc in anchor.Descendants())
        {
            if (desc.Name.LocalName == "cNvPr")
            {
                string? hid = (string?)desc.Attribute("hidden");
                if (hid is "1" or "true" or "True")
                    return true;
            }
        }

        string tag = anchor.Name.LocalName;
        if (tag == "twoCellAnchor")
        {
            XElement? frm = null, to = null;
            foreach (var ch in anchor.Elements())
            {
                if (ch.Name.LocalName == "from") frm = ch;
                else if (ch.Name.LocalName == "to") to = ch;
            }
            if (frm != null && to != null)
            {
                static long GetLong(XElement p, string name)
                {
                    foreach (var sub in p.Elements())
                        if (sub.Name.LocalName == name && long.TryParse(sub.Value.Trim(), out long v))
                            return v;
                    return 0;
                }

                long c1 = GetLong(frm, "col"), r1 = GetLong(frm, "row");
                long c2 = GetLong(to, "col"), r2 = GetLong(to, "row");
                long co1 = GetLong(frm, "colOff"), ro1 = GetLong(frm, "rowOff");
                long co2 = GetLong(to, "colOff"), ro2 = GetLong(to, "rowOff");

                if (c1 == c2 && r1 == r2 &&
                    Math.Abs(co2 - co1) < PhantomEmuThreshold &&
                    Math.Abs(ro2 - ro1) < PhantomEmuThreshold)
                    return true;

                if ((c1 == c2 && Math.Abs(co2 - co1) == 0) || (r1 == r2 && Math.Abs(ro2 - ro1) == 0))
                    return true;
            }
        }
        else if (tag is "oneCellAnchor" or "absoluteAnchor")
        {
            foreach (var ch in anchor.Elements())
            {
                if (ch.Name.LocalName == "ext")
                {
                    if (long.TryParse((string?)ch.Attribute("cx"), out long cx) &&
                        long.TryParse((string?)ch.Attribute("cy"), out long cy))
                    {
                        if ((cx < PhantomEmuThreshold && cy < PhantomEmuThreshold) || cx == 0 || cy == 0)
                            return true;
                    }
                }
            }
        }
        return false;
    }
}
