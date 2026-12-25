using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Xml.Linq;

namespace ExcelDoctor.Core;

public static class ExcelTools
{
    private sealed class SimpleZip
    {
        public readonly Dictionary<string, byte[]> Files = new(StringComparer.OrdinalIgnoreCase);
        public readonly Dictionary<string, string> Canon = new(StringComparer.OrdinalIgnoreCase);
        public readonly List<string> Order = new();

        public SimpleZip() { }

        public SimpleZip(SimpleZip other)
        {
            foreach (var k in other.Order)
            {
                if (other.Files.TryGetValue(k, out var data))
                {
                    Files[k] = data;
                    Canon[k] = other.Canon[k];
                    Order.Add(k);
                }
            }
        }

        public static SimpleZip Load(string path)
        {
            byte[] raw;
            using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite, 131072))
            {
                raw = new byte[fs.Length];
                int off = 0;
                while (off < raw.Length)
                {
                    int rd = fs.Read(raw, off, raw.Length - off);
                    if (rd == 0) break;
                    off += rd;
                }
            }
            if (raw.Length >= 8 && raw[0] == 0xD0 && raw[1] == 0xCF && raw[2] == 0x11 && raw[3] == 0xE0)
                throw new InvalidOperationException("File đang đặt mật khẩu mở file hoặc định dạng .xls cũ.");

            var z = new SimpleZip();
            using var ms = new MemoryStream(raw, writable: false);
            using var zip = new ZipArchive(ms, ZipArchiveMode.Read);
            foreach (var e in zip.Entries)
            {
                if (string.IsNullOrEmpty(e.Name)) continue;
                string norm = e.FullName.Replace('\\', '/').TrimStart('/');
                using var s = e.Open();
                using var ems = new MemoryStream((int)Math.Min(e.Length, int.MaxValue));
                s.CopyTo(ems);
                z.Set(norm, ems.ToArray());
            }
            return z;
        }

        public bool Has(string p) => Files.ContainsKey(p);
        public byte[] Get(string p) => Files[p];
        public void Set(string p, byte[] data)
        {
            if (!Files.ContainsKey(p)) { Order.Add(p); Canon[p] = p; }
            Files[p] = data;
        }
        public void SetText(string p, string text) => Set(p, Encoding.UTF8.GetBytes(text));
        public void Delete(string p) { Files.Remove(p); Canon.Remove(p); }
        public List<string> ListPaths() => Canon.Values.ToList();

        public void RemoveCtOverride(string part)
        {
            if (!Has("[Content_Types].xml")) return;
            var doc = OoxmlUtils.ParseXml(Get("[Content_Types].xml"));
            if (doc.Root == null) return;
            string tgt = "/" + part.TrimStart('/');
            bool mod = false;
            foreach (var el in doc.Root.Elements().ToList())
            {
                if (el.Name.LocalName == "Override" &&
                    string.Equals((string?)el.Attribute("PartName"), tgt, StringComparison.OrdinalIgnoreCase))
                {
                    el.Remove(); mod = true;
                }
            }
            if (mod) Set("[Content_Types].xml", OoxmlUtils.SerializeXml(doc));
        }

        public void RemoveRelsByIds(string src, HashSet<string> rids)
        {
            if (rids.Count == 0) return;
            string rp = OoxmlUtils.GetRelsPath(src);
            if (!Has(rp)) return;
            var doc = OoxmlUtils.ParseXml(Get(rp));
            if (doc.Root == null) return;
            bool mod = false;
            foreach (var el in doc.Root.Elements().ToList())
            {
                if (el.Name.LocalName == "Relationship" && rids.Contains((string?)el.Attribute("Id") ?? ""))
                { el.Remove(); mod = true; }
            }
            if (!mod) return;
            if (doc.Root.Elements().Any(e => e.Name.LocalName == "Relationship"))
                Set(rp, OoxmlUtils.SerializeXml(doc));
            else
                Delete(rp);
        }

        public void RemoveRelsPointingTo(HashSet<string> targets)
        {
            foreach (var p in ListPaths())
            {
                if (!p.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)) continue;
                string src = OoxmlUtils.RelsPathToSource(p);
                var doc = OoxmlUtils.ParseXml(Get(p));
                if (doc.Root == null) continue;
                bool mod = false;
                foreach (var el in doc.Root.Elements().ToList())
                {
                    if (el.Name.LocalName != "Relationship") continue;
                    if (string.Equals((string?)el.Attribute("TargetMode"), "External", StringComparison.OrdinalIgnoreCase)) continue;
                    string resolved = OoxmlUtils.ResolveRelTarget(src, (string?)el.Attribute("Target") ?? "");
                    if (targets.Contains(resolved)) { el.Remove(); mod = true; }
                }
                if (!mod) continue;
                if (doc.Root.Elements().Any(e => e.Name.LocalName == "Relationship")) Set(p, OoxmlUtils.SerializeXml(doc));
                else Delete(p);
            }
        }

        public HashSet<string> GetAllReferenced()
        {
            var refs = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var p in ListPaths())
            {
                if (!p.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)) continue;
                string src = OoxmlUtils.RelsPathToSource(p);
                try
                {
                    foreach (var (_, (_, tgt, mode)) in OoxmlUtils.ParseRels(Get(p)))
                    {
                        if (!string.Equals(mode, "External", StringComparison.OrdinalIgnoreCase) && !string.IsNullOrEmpty(tgt))
                            refs.Add(OoxmlUtils.ResolveRelTarget(src, tgt));
                    }
                }
                catch { }
            }
            return refs;
        }

        public void Save(string outPath)
        {
            string? dir = Path.GetDirectoryName(Path.GetFullPath(outPath));
            if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);
            string tmp = outPath + ".tmp_excel_doctor";
            try
            {
                using (var fs = new FileStream(tmp, FileMode.Create, FileAccess.Write, FileShare.None, 131072))
                using (var z = new ZipArchive(fs, ZipArchiveMode.Create))
                {
                    var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    foreach (var k in Order)
                    {
                        if (Files.TryGetValue(k, out var d) && seen.Add(k))
                        {
                            var e = z.CreateEntry(Canon[k], CompressionLevel.Optimal);
                            using var s = e.Open();
                            s.Write(d, 0, d.Length);
                        }
                    }
                    foreach (var kv in Canon)
                    {
                        if (seen.Add(kv.Key) && Files.TryGetValue(kv.Key, out var d))
                        {
                            var e = z.CreateEntry(kv.Value, CompressionLevel.Optimal);
                            using var s = e.Open();
                            s.Write(d, 0, d.Length);
                        }
                    }
                }
                File.Move(tmp, outPath, overwrite: true);
            }
            finally
            {
                if (File.Exists(tmp)) { try { File.Delete(tmp); } catch { } }
            }
        }
    }

    private static List<(string Name, string Rid, string XmlPath)> GetSheets(SimpleZip pkg)
    {
        var list = new List<(string, string, string)>();
        if (!pkg.Has("xl/workbook.xml")) return list;
        var doc = OoxmlUtils.ParseXml(pkg.Get("xl/workbook.xml"));
        if (doc.Root == null) return list;
        string rp = OoxmlUtils.GetRelsPath("xl/workbook.xml");
        var rels = pkg.Has(rp) ? OoxmlUtils.ParseRels(pkg.Get(rp)) : new();
        foreach (var el in doc.Root.Descendants())
        {
            if (el.Name.LocalName != "sheet") continue;
            string nm = (string?)el.Attribute("name") ?? "Sheet";
            string rid = (string?)el.Attribute(OoxmlUtils.NsRelDoc + "id") ?? "";
            if (rels.TryGetValue(rid, out var r))
            {
                string tgt = OoxmlUtils.ResolveRelTarget("xl/workbook.xml", r.Target);
                if (pkg.Has(tgt)) list.Add((nm, rid, tgt));
            }
        }
        return list;
    }

    private static string SafeFileName(string name)
    {
        var invalid = Path.GetInvalidFileNameChars();
        var sb = new StringBuilder(name.Length);
        foreach (char c in name) sb.Append(invalid.Contains(c) ? '_' : c);
        string s = sb.ToString().Trim(' ', '.');
        return string.IsNullOrEmpty(s) ? "Sheet" : s;
    }

    private static string SafeSheetName(string name)
    {
        char[] bad = { '\\', '/', ':', '*', '?', '[', ']' };
        var sb = new StringBuilder(name.Length);
        foreach (char c in name) sb.Append(bad.Contains(c) ? '_' : c);
        string s = sb.ToString();
        if (string.IsNullOrEmpty(s)) s = "Sheet";
        return s.Length > 31 ? s[..31] : s;
    }

    public static ToolResult SplitWorkbookBySheets(string inputPath, string outputDir)
    {
        var res = new ToolResult { OutputPath = outputDir };
        try
        {
            var orig = SimpleZip.Load(inputPath);
            var sheets = GetSheets(orig);
            if (sheets.Count == 0) { res.ErrorMessage = "File Excel không có Worksheet nào để tách."; return res; }
            Directory.CreateDirectory(outputDir);
            string ext = Path.GetExtension(inputPath).Equals(".xlsm", StringComparison.OrdinalIgnoreCase) ? ".xlsm" : ".xlsx";
            var usedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            int ok = 0;

            for (int keepIdx = 0; keepIdx < sheets.Count; keepIdx++)
            {
                var (keepName, keepRid, _) = sheets[keepIdx];
                var copy = new SimpleZip(orig);
                var wbd = OoxmlUtils.ParseXml(copy.Get("xl/workbook.xml"));
                var dropRids = new HashSet<string>(StringComparer.Ordinal);

                foreach (var ch in wbd.Root!.Elements().ToList())
                {
                    if (ch.Name.LocalName == "sheets")
                    {
                        foreach (var sh in ch.Elements().ToList())
                        {
                            if (sh.Name.LocalName != "sheet") continue;
                            string rid = (string?)sh.Attribute(OoxmlUtils.NsRelDoc + "id") ?? "";
                            if (rid != keepRid) { dropRids.Add(rid); sh.Remove(); }
                            else sh.Attribute("state")?.Remove();
                        }
                    }
                    else if (ch.Name.LocalName == "bookViews")
                    {
                        foreach (var bv in ch.Elements())
                        {
                            bv.Attribute("activeTab")?.Remove();
                            bv.Attribute("firstSheet")?.Remove();
                        }
                    }
                    else if (ch.Name.LocalName == "definedNames")
                    {
                        foreach (var dn in ch.Elements().ToList())
                        {
                            var lsid = dn.Attribute("localSheetId");
                            if (lsid != null)
                            {
                                if (int.TryParse(lsid.Value, out int idx) && idx == keepIdx) lsid.Value = "0";
                                else dn.Remove();
                            }
                        }
                        if (!ch.Elements().Any()) ch.Remove();
                    }
                }
                copy.Set("xl/workbook.xml", OoxmlUtils.SerializeXml(wbd));
                copy.RemoveRelsByIds("xl/workbook.xml", dropRids);

                if (copy.Has("xl/calcChain.xml"))
                {
                    copy.Delete("xl/calcChain.xml");
                    copy.RemoveCtOverride("xl/calcChain.xml");
                    copy.RemoveRelsPointingTo(new(StringComparer.OrdinalIgnoreCase) { "xl/calcChain.xml" });
                }

                string[] prefs = { "xl/worksheets/", "xl/drawings/", "xl/media/", "xl/charts/", "xl/tables/",
                    "xl/comments", "xl/threadedcomments/", "xl/embeddings/", "xl/ctrlprops/", "xl/activex/",
                    "xl/printersettings/", "xl/pivottables/", "xl/pivotcache/" };
                for (int pass = 0; pass < 5; pass++)
                {
                    var refs = copy.GetAllReferenced();
                    bool removed = false;
                    foreach (var p in copy.ListPaths())
                    {
                        if (p.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)) continue;
                        string low = p.ToLowerInvariant();
                        if (!prefs.Any(pr => low.StartsWith(pr))) continue;
                        if (!refs.Contains(p))
                        {
                            copy.Delete(p); copy.RemoveCtOverride(p);
                            string rp = OoxmlUtils.GetRelsPath(p);
                            if (copy.Has(rp)) copy.Delete(rp);
                            removed = true;
                        }
                    }
                    if (!removed) break;
                }

                string baseFn = SafeFileName(keepName);
                string fn = baseFn;
                int n = 2;
                while (!usedNames.Add(fn)) fn = $"{baseFn}_{n++}";
                copy.Save(Path.Combine(outputDir, fn + ext));
                ok++;
                res.Logs.Add($"• Sheet \"{keepName}\" → {fn}{ext}");
            }

            res.Success = ok > 0;
            res.Summary = $"Đã tách thành công {ok}/{sheets.Count} Worksheet thành file riêng!";
        }
        catch (Exception ex) { res.ErrorMessage = ex.Message; }
        return res;
    }

    public static ToolResult MergeWorkbooks(List<string> inputPaths, string outputPath)
    {
        var res = new ToolResult { OutputPath = outputPath };
        try
        {
            var outPkg = new SimpleZip();
            var ssRoot = new XElement(OoxmlUtils.NsMain + "sst");
            var ssDoc = new XDocument(new XDeclaration("1.0", "UTF-8", "yes"), ssRoot);
            var sigToIdx = new Dictionary<string, int>(StringComparer.Ordinal);
            int totalRefs = 0;

            var wbSheetsXml = new StringBuilder();
            var wbRelsXml = new StringBuilder();
            var ctOverridesXml = new StringBuilder();
            var usedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            int sheetCounter = 0;

            foreach (var fpath in inputPaths)
            {
                SimpleZip src;
                try { src = SimpleZip.Load(fpath); }
                catch (Exception ex) { res.Logs.Add($"• Bỏ qua {Path.GetFileName(fpath)}: {ex.Message}"); continue; }

                var srcSis = new List<XElement>();
                if (src.Has("xl/sharedStrings.xml"))
                {
                    var sd = OoxmlUtils.ParseXml(src.Get("xl/sharedStrings.xml"));
                    if (sd.Root != null)
                        srcSis.AddRange(sd.Root.Elements().Where(e => e.Name.LocalName == "si"));
                }

                var dateStyles = DetectDateStyles(src);
                string stem = Path.GetFileNameWithoutExtension(fpath);

                foreach (var (origName, _, xmlPath) in GetSheets(src))
                {
                    var sdoc = OoxmlUtils.ParseXml(src.Get(xmlPath));
                    if (sdoc.Root == null) continue;

                    foreach (var ch in sdoc.Root.Elements().ToList())
                    {
                        string ln = ch.Name.LocalName;
                        if (ln is "drawing" or "legacyDrawing" or "legacyDrawingHF" or "controls" or
                            "oleObjects" or "tableParts" or "hyperlinks" or "conditionalFormatting" or "extLst")
                            ch.Remove();
                        else if (ln == "pageSetup")
                            ch.Attribute(OoxmlUtils.NsRelDoc + "id")?.Remove();
                        else if (ln == "sheetViews")
                            foreach (var sv in ch.Elements()) sv.Attribute("tabSelected")?.Remove();
                    }

                    foreach (var el in sdoc.Root.Descendants())
                    {
                        string ln = el.Name.LocalName;
                        if (ln == "c")
                        {
                            var sa = el.Attribute("s");
                            if (sa != null)
                            {
                                if (int.TryParse(sa.Value, out int osi) && dateStyles.Contains(osi)) sa.Value = "1";
                                else sa.Remove();
                            }
                            if ((string?)el.Attribute("t") == "s")
                            {
                                var v = el.Elements().FirstOrDefault(x => x.Name.LocalName == "v");
                                if (v != null && int.TryParse(v.Value.Trim(), out int oi) && oi >= 0 && oi < srcSis.Count)
                                {
                                    string sig = srcSis[oi].ToString(SaveOptions.DisableFormatting);
                                    if (!sigToIdx.TryGetValue(sig, out int ni))
                                    {
                                        ni = sigToIdx.Count;
                                        sigToIdx[sig] = ni;
                                        ssRoot.Add(new XElement(srcSis[oi]));
                                    }
                                    v.Value = ni.ToString();
                                    totalRefs++;
                                }
                            }
                        }
                        else if (ln == "row") { el.Attribute("s")?.Remove(); el.Attribute("customFormat")?.Remove(); }
                        else if (ln == "col") el.Attribute("style")?.Remove();
                    }

                    string baseNm = SafeSheetName(origName);
                    string finalNm = baseNm;
                    if (usedNames.Contains(finalNm)) finalNm = SafeSheetName($"{baseNm}_{stem}");
                    int dup = 2;
                    while (!usedNames.Add(finalNm))
                    {
                        string suf = $"_{dup++}";
                        finalNm = SafeSheetName((baseNm.Length + suf.Length > 31 ? baseNm[..(31 - suf.Length)] : baseNm) + suf);
                    }

                    sheetCounter++;
                    string relTarget = $"worksheets/sheet{sheetCounter}.xml";
                    string fullPart = $"xl/{relTarget}";
                    string rid = $"rId{sheetCounter + 2}";
                    outPkg.Set(fullPart, OoxmlUtils.SerializeXml(sdoc));

                    string esc = System.Security.SecurityElement.Escape(finalNm) ?? finalNm;
                    wbSheetsXml.Append($"<sheet name=\"{esc}\" sheetId=\"{sheetCounter}\" r:id=\"{rid}\"/>");
                    wbRelsXml.Append($"<Relationship Id=\"{rid}\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"{relTarget}\"/>");
                    ctOverridesXml.Append($"<Override PartName=\"/{fullPart}\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>");
                    res.Logs.Add($"• [{Path.GetFileName(fpath)}] → Sheet \"{finalNm}\"");
                }
            }

            if (sheetCounter == 0) { res.ErrorMessage = "Không đọc được Worksheet nào từ các file đã chọn."; return res; }

            ssRoot.SetAttributeValue("count", totalRefs);
            ssRoot.SetAttributeValue("uniqueCount", sigToIdx.Count);
            outPkg.Set("xl/sharedStrings.xml", OoxmlUtils.SerializeXml(ssDoc));

            outPkg.SetText("[Content_Types].xml",
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
                "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>" +
                "<Default Extension=\"xml\" ContentType=\"application/xml\"/>" +
                "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>" +
                "<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>" +
                "<Override PartName=\"/xl/sharedStrings.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml\"/>" +
                ctOverridesXml + "</Types>");

            outPkg.SetText("_rels/.rels",
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/>" +
                "</Relationships>");

            outPkg.SetText("xl/workbook.xml",
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">" +
                $"<sheets>{wbSheetsXml}</sheets></workbook>");

            outPkg.SetText("xl/_rels/workbook.xml.rels",
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>" +
                "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings\" Target=\"sharedStrings.xml\"/>" +
                wbRelsXml + "</Relationships>");

            outPkg.SetText("xl/styles.xml",
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">" +
                "<fonts count=\"1\"><font><sz val=\"11\"/><name val=\"Calibri\"/></font></fonts>" +
                "<fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill></fills>" +
                "<borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders>" +
                "<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>" +
                "<cellXfs count=\"2\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/>" +
                "<xf numFmtId=\"14\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyNumberFormat=\"1\"/></cellXfs>" +
                "<cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles></styleSheet>");

            outPkg.Save(outputPath);
            res.Success = true;
            res.Summary = $"Đã gộp thành công {sheetCounter} Worksheet từ {inputPaths.Count} file Excel!";
        }
        catch (Exception ex) { res.ErrorMessage = ex.Message; }
        return res;
    }

    private static HashSet<int> DetectDateStyles(SimpleZip pkg)
    {
        var dateStyles = new HashSet<int>();
        if (!pkg.Has("xl/styles.xml")) return dateStyles;
        var doc = OoxmlUtils.ParseXml(pkg.Get("xl/styles.xml"));
        if (doc.Root == null) return dateStyles;

        var dateFmts = new HashSet<int> { 14, 15, 16, 17, 18, 19, 20, 21, 22, 45, 46, 47 };
        foreach (var nf in doc.Root.Descendants().Where(e => e.Name.LocalName == "numFmt"))
        {
            if (int.TryParse((string?)nf.Attribute("numFmtId"), out int id))
            {
                string code = ((string?)nf.Attribute("formatCode") ?? "").ToLowerInvariant();
                if (code.Contains("yy") || code.Contains("dd") || (code.Contains("mm") && (code.Contains('/') || code.Contains('-'))))
                    dateFmts.Add(id);
            }
        }
        var xfs = doc.Root.Elements().FirstOrDefault(e => e.Name.LocalName == "cellXfs");
        if (xfs != null)
        {
            int idx = 0;
            foreach (var xf in xfs.Elements().Where(e => e.Name.LocalName == "xf"))
            {
                if (int.TryParse((string?)xf.Attribute("numFmtId"), out int nfid) && dateFmts.Contains(nfid))
                    dateStyles.Add(idx);
                idx++;
            }
        }
        return dateStyles;
    }

    public static ToolResult ExtractMediaAndEmbeddings(string inputPath, string outputDir)
    {
        var res = new ToolResult { OutputPath = outputDir };
        try
        {
            var pkg = SimpleZip.Load(inputPath);
            int imgCnt = 0, embCnt = 0;
            long totalBytes = 0;

            foreach (var p in pkg.ListPaths())
            {
                string low = p.ToLowerInvariant();
                bool isImg = low.StartsWith("xl/media/");
                bool isEmb = low.StartsWith("xl/embeddings/");
                if (!isImg && !isEmb) continue;

                string sub = Path.Combine(outputDir, isImg ? "Media" : "OLE_Embeddings");
                Directory.CreateDirectory(sub);
                string fn = SafeFileName(Path.GetFileName(p));
                byte[] data = pkg.Get(p);
                File.WriteAllBytes(Path.Combine(sub, fn), data);
                totalBytes += data.Length;
                if (isImg) imgCnt++; else embCnt++;
                res.Logs.Add($"• Xuất: {fn} ({OoxmlUtils.FormatSize(data.Length)})");
            }

            if (imgCnt == 0 && embCnt == 0) { res.ErrorMessage = "File Excel này không chứa hình ảnh hay file nhúng OLE nào."; return res; }
            res.Success = true;
            res.Summary = $"Đã trích xuất {imgCnt} hình ảnh và {embCnt} file OLE ({OoxmlUtils.FormatSize(totalBytes)})!";
        }
        catch (Exception ex) { res.ErrorMessage = ex.Message; }
        return res;
    }

    public static ToolResult UnhideAllSheets(string inputPath, string outputPath)
    {
        var res = new ToolResult { OutputPath = outputPath };
        try
        {
            var pkg = SimpleZip.Load(inputPath);
            var wbd = OoxmlUtils.ParseXml(pkg.Get("xl/workbook.xml"));
            int cnt = 0;
            foreach (var sh in wbd.Root!.Descendants().Where(e => e.Name.LocalName == "sheet"))
            {
                var st = sh.Attribute("state");
                if (st != null && st.Value != "visible")
                {
                    res.Logs.Add($"• Hiện lại Sheet \"{(string?)sh.Attribute("name")}\" (trạng thái cũ: {st.Value})");
                    st.Remove();
                    cnt++;
                }
            }
            if (cnt == 0) { res.ErrorMessage = "File Excel này không có Sheet nào đang bị ẩn."; return res; }
            pkg.Set("xl/workbook.xml", OoxmlUtils.SerializeXml(wbd));
            pkg.Save(outputPath);
            res.Success = true;
            res.Summary = $"Đã hiện lại toàn bộ {cnt} Sheet bị ẩn thành công!";
        }
        catch (Exception ex) { res.ErrorMessage = ex.Message; }
        return res;
    }

    public static ToolResult ConvertFormulasToValues(string inputPath, string outputPath)
    {
        var res = new ToolResult { OutputPath = outputPath };
        try
        {
            var pkg = SimpleZip.Load(inputPath);
            int fCnt = 0, extCnt = 0;
            foreach (var (_, _, xmlPath) in GetSheets(pkg))
            {
                var doc = OoxmlUtils.ParseXml(pkg.Get(xmlPath));
                bool mod = false;
                foreach (var c in doc.Root!.Descendants().Where(e => e.Name.LocalName == "c"))
                {
                    var f = c.Elements().FirstOrDefault(e => e.Name.LocalName == "f");
                    if (f != null) { f.Remove(); fCnt++; mod = true; }
                }
                if (mod) pkg.Set(xmlPath, OoxmlUtils.SerializeXml(doc));
            }
            if (pkg.Has("xl/calcChain.xml"))
            {
                pkg.Delete("xl/calcChain.xml");
                pkg.RemoveCtOverride("xl/calcChain.xml");
                pkg.RemoveRelsPointingTo(new(StringComparer.OrdinalIgnoreCase) { "xl/calcChain.xml" });
            }
            var extParts = pkg.ListPaths().Where(p => p.StartsWith("xl/externalLinks/", StringComparison.OrdinalIgnoreCase)).ToHashSet(StringComparer.OrdinalIgnoreCase);
            if (extParts.Count > 0)
            {
                if (pkg.Has("xl/workbook.xml"))
                {
                    var wbd = OoxmlUtils.ParseXml(pkg.Get("xl/workbook.xml"));
                    var er = wbd.Root!.Elements().FirstOrDefault(e => e.Name.LocalName == "externalReferences");
                    if (er != null) { er.Remove(); pkg.Set("xl/workbook.xml", OoxmlUtils.SerializeXml(wbd)); }
                }
                pkg.RemoveRelsPointingTo(extParts);
                foreach (var p in extParts) { pkg.Delete(p); pkg.RemoveCtOverride(p); extCnt++; }
            }
            pkg.Save(outputPath);
            res.Logs.Add($"• Đã chuyển {fCnt:N0} ô công thức sang Giá trị (Values Only).");
            if (extCnt > 0) res.Logs.Add($"• Đã gỡ bỏ {extCnt} liên kết ngoài (externalLinks).");
            res.Success = true;
            res.Summary = $"Đã chuyển {fCnt:N0} công thức thành Giá trị thành công!";
        }
        catch (Exception ex) { res.ErrorMessage = ex.Message; }
        return res;
    }

    public static ToolResult RemoveAllHyperlinks(string inputPath, string outputPath)
    {
        var res = new ToolResult { OutputPath = outputPath };
        try
        {
            var pkg = SimpleZip.Load(inputPath);
            int cnt = 0;
            foreach (var (_, _, xmlPath) in GetSheets(pkg))
            {
                var doc = OoxmlUtils.ParseXml(pkg.Get(xmlPath));
                var rids = new HashSet<string>(StringComparer.Ordinal);
                bool mod = false;
                foreach (var hlGroup in doc.Root!.Elements().Where(e => e.Name.LocalName == "hyperlinks").ToList())
                {
                    foreach (var hl in hlGroup.Elements().Where(e => e.Name.LocalName == "hyperlink"))
                    {
                        cnt++;
                        string? rid = (string?)hl.Attribute(OoxmlUtils.NsRelDoc + "id");
                        if (!string.IsNullOrEmpty(rid)) rids.Add(rid);
                    }
                    hlGroup.Remove();
                    mod = true;
                }
                if (mod)
                {
                    pkg.Set(xmlPath, OoxmlUtils.SerializeXml(doc));
                    pkg.RemoveRelsByIds(xmlPath, rids);
                }
            }
            if (cnt == 0) { res.ErrorMessage = "File Excel này không chứa Hyperlink nào."; return res; }
            pkg.Save(outputPath);
            res.Logs.Add($"• Đã xóa {cnt:N0} siêu liên kết (Hyperlinks), giữ nguyên toàn bộ nội dung chữ.");
            res.Success = true;
            res.Summary = $"Đã xóa sạch {cnt:N0} Hyperlinks thừa!";
        }
        catch (Exception ex) { res.ErrorMessage = ex.Message; }
        return res;
    }
}
