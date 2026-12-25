using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Xml.Linq;

namespace ExcelDoctor.Core;

public static class ExcelCleaner
{
    private static readonly Dictionary<string, string> ImageMimeByExt = new(StringComparer.OrdinalIgnoreCase)
    {
        ["jpg"] = "image/jpeg",
        ["jpeg"] = "image/jpeg",
        ["png"] = "image/png",
        ["gif"] = "image/gif",
        ["bmp"] = "image/bmp",
        ["tif"] = "image/tiff",
        ["tiff"] = "image/tiff",
        ["webp"] = "image/webp"
    };

    private static readonly HashSet<string> SupportedImageExts = new(StringComparer.OrdinalIgnoreCase)
    {
        ".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff", ".webp"
    };

    public static string DefaultOutputPath(string inputPath, string? outputDir = null, string suffix = "_fixed")
    {
        string stem = Path.GetFileNameWithoutExtension(inputPath);
        string ext = Path.GetExtension(inputPath);
        string dir = !string.IsNullOrWhiteSpace(outputDir)
            ? outputDir
            : Path.GetDirectoryName(Path.GetFullPath(inputPath)) ?? ".";
        return Path.Combine(dir, $"{stem}{suffix}{ext}");
    }

    public static CleanResult Clean(
        string inputPath,
        string? outputPath = null,
        CleanOptions? options = null,
        Action<double, string>? progress = null)
    {
        var sw = Stopwatch.StartNew();
        var opts = options ?? new CleanOptions();
        string outPath = string.IsNullOrWhiteSpace(outputPath) ? DefaultOutputPath(inputPath) : outputPath;
        var res = new CleanResult { InputPath = inputPath, OutputPath = outPath };

        if (!File.Exists(inputPath))
        {
            res.ErrorMessage = $"Không tìm thấy file: {inputPath}";
            return res;
        }

        string ext = Path.GetExtension(inputPath).ToLowerInvariant();
        if (ext is not (".xlsx" or ".xlsm" or ".xltx" or ".xltm"))
        {
            res.ErrorMessage = $"Chỉ hỗ trợ định dạng .xlsx / .xlsm (không hỗ trợ '{ext}').";
            return res;
        }

        res.OriginalSizeBytes = new FileInfo(inputPath).Length;

        try
        {
            progress?.Invoke(0.05, "Đang mở và đọc cấu trúc file Excel...");
            var pkg = new OoxmlPackage(inputPath);

            var allSheets = GetSheetList(pkg);
            var targetSheets = opts.SelectedSheets != null
                ? allSheets.Where(s => opts.SelectedSheets.Contains(s.Name)).ToList()
                : allSheets;

            res.Logs.Add($"Bắt đầu tối ưu hóa: {Path.GetFileName(inputPath)} ({OoxmlUtils.FormatSize(res.OriginalSizeBytes)})");
            res.Logs.Add($"Phạm vi xử lý: {targetSheets.Count}/{allSheets.Count} sheet.");

            progress?.Invoke(0.20, "Đang xử lý Objects / Shapes / Drawings...");
            CleanDrawingsAndObjects(pkg, targetSheets, opts, res.Stats, res.Logs);

            progress?.Invoke(0.40, "Đang nén và tối ưu hóa hình ảnh đính kèm...");
            CompressImages(pkg, opts, res.Stats, res.Logs);

            progress?.Invoke(0.58, "Đang cắt gọn dòng/cột định dạng thừa...");
            TrimExcessCells(pkg, targetSheets, opts, res.Stats, res.Logs);

            progress?.Invoke(0.72, "Đang dọn dẹp Styles rác...");
            CleanUnusedStyles(pkg, opts, res.Stats, res.Logs);

            progress?.Invoke(0.82, "Đang dọn dẹp SharedStrings & Defined Names lỗi...");
            CleanSharedStrings(pkg, opts, res.Stats, res.Logs);
            CleanBrokenDefinedNames(pkg, opts, res.Stats, res.Logs);

            progress?.Invoke(0.90, "Đang dọn dữ liệu rác hệ thống...");
            CleanSystemJunk(pkg, opts, res.Stats, res.Logs);

            progress?.Invoke(0.95, "Đang đóng gói và nén lại file Excel...");
            pkg.Save(outPath);

            res.NewSizeBytes = new FileInfo(outPath).Length;
            sw.Stop();
            res.ElapsedSeconds = sw.Elapsed.TotalSeconds;
            res.Success = true;
            res.Logs.Add(
                $"Hoàn tất trong {res.ElapsedSeconds:F2}s! Dung lượng: " +
                $"{OoxmlUtils.FormatSize(res.OriginalSizeBytes)} → {OoxmlUtils.FormatSize(res.NewSizeBytes)} " +
                $"(giảm {res.ReductionPercent:F1}%).");
            progress?.Invoke(1.0, "Hoàn tất!");
        }
        catch (Exception ex)
        {
            sw.Stop();
            res.ElapsedSeconds = sw.Elapsed.TotalSeconds;
            res.Success = false;
            res.ErrorMessage = ex.Message;
        }

        return res;
    }

    private sealed class OoxmlPackage
    {
        private readonly Dictionary<string, byte[]> _files = new(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, string> _canonicalNames = new(StringComparer.OrdinalIgnoreCase);
        private readonly List<string> _order = new();

        public OoxmlPackage(string inputPath)
        {
            // Đọc tuần tự 1 lần vào RAM (cực nhanh ngay cả trên ổ mạng LAN như X:\)
            byte[] raw;
            using (var fs = new FileStream(inputPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite, 131072))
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
                throw new InvalidOperationException("File Excel đang đặt mật khẩu mở file hoặc là file .xls cũ. Hãy mở bằng Excel, tắt mật khẩu và Save As .xlsx trước.");

            using var msZip = new MemoryStream(raw, writable: false);
            using var zip = new ZipArchive(msZip, ZipArchiveMode.Read);
            foreach (var entry in zip.Entries)
            {
                if (string.IsNullOrEmpty(entry.Name)) continue;
                string norm = entry.FullName.Replace('\\', '/');
                using var s = entry.Open();
                using var ms = new MemoryStream((int)Math.Min(entry.Length, int.MaxValue));
                s.CopyTo(ms);
                _files[norm] = ms.ToArray();
                _canonicalNames[norm] = norm;
                _order.Add(norm);
            }
        }

        public bool Has(string path) => _files.ContainsKey(path);
        public byte[] Get(string path) => _files[path];

        public void Set(string path, byte[] data)
        {
            if (!_files.ContainsKey(path))
            {
                _order.Add(path);
                _canonicalNames[path] = path;
            }
            _files[path] = data;
        }

        public bool Delete(string path)
        {
            _canonicalNames.Remove(path);
            return _files.Remove(path);
        }

        public List<string> ListPaths() => _canonicalNames.Values.ToList();

        public void RemoveContentTypeOverride(string partPath)
        {
            if (!Has("[Content_Types].xml")) return;
            var doc = OoxmlUtils.ParseXml(Get("[Content_Types].xml"));
            if (doc.Root == null) return;
            string targetPart = "/" + partPath.TrimStart('/');
            bool changed = false;
            foreach (var el in doc.Root.Elements().ToList())
            {
                if (el.Name.LocalName == "Override" &&
                    string.Equals((string?)el.Attribute("PartName"), targetPart, StringComparison.OrdinalIgnoreCase))
                {
                    el.Remove();
                    changed = true;
                }
            }
            if (changed) Set("[Content_Types].xml", OoxmlUtils.SerializeXml(doc));
        }

        public void EnsureContentTypeDefault(string ext, string contentType)
        {
            if (!Has("[Content_Types].xml")) return;
            string cleanExt = ext.TrimStart('.').ToLowerInvariant();
            var doc = OoxmlUtils.ParseXml(Get("[Content_Types].xml"));
            if (doc.Root == null) return;
            foreach (var el in doc.Root.Elements())
            {
                if (el.Name.LocalName == "Default" &&
                    string.Equals((string?)el.Attribute("Extension"), cleanExt, StringComparison.OrdinalIgnoreCase))
                    return;
            }
            var newEl = new XElement(OoxmlUtils.NsCt + "Default",
                new XAttribute("Extension", cleanExt),
                new XAttribute("ContentType", contentType));

            var lastDefault = doc.Root.Elements().LastOrDefault(e => e.Name.LocalName == "Default");
            if (lastDefault != null) lastDefault.AddAfterSelf(newEl);
            else doc.Root.AddFirst(newEl);
            Set("[Content_Types].xml", OoxmlUtils.SerializeXml(doc));
        }

        public void RemoveRelsByIds(string sourcePart, HashSet<string> ridsToRemove)
        {
            if (ridsToRemove.Count == 0) return;
            string relsPath = OoxmlUtils.GetRelsPath(sourcePart);
            if (!Has(relsPath)) return;
            var doc = OoxmlUtils.ParseXml(Get(relsPath));
            if (doc.Root == null) return;
            bool changed = false;
            foreach (var rel in doc.Root.Elements().ToList())
            {
                if (rel.Name.LocalName == "Relationship" &&
                    ridsToRemove.Contains((string?)rel.Attribute("Id") ?? ""))
                {
                    rel.Remove();
                    changed = true;
                }
            }
            if (!changed) return;
            if (doc.Root.Elements().Any(e => e.Name.LocalName == "Relationship"))
                Set(relsPath, OoxmlUtils.SerializeXml(doc));
            else
                Delete(relsPath);
        }

        public void RemoveRelsPointingTo(HashSet<string> targetPaths)
        {
            if (targetPaths.Count == 0) return;
            var normTargets = new HashSet<string>(targetPaths.Select(p => p.TrimStart('/')), StringComparer.OrdinalIgnoreCase);

            foreach (var path in ListPaths())
            {
                if (!path.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)) continue;
                string sourcePart = OoxmlUtils.RelsPathToSource(path);
                var doc = OoxmlUtils.ParseXml(Get(path));
                if (doc.Root == null) continue;
                bool changed = false;
                foreach (var rel in doc.Root.Elements().ToList())
                {
                    if (rel.Name.LocalName != "Relationship") continue;
                    if (string.Equals((string?)rel.Attribute("TargetMode"), "External", StringComparison.OrdinalIgnoreCase)) continue;
                    string target = (string?)rel.Attribute("Target") ?? "";
                    if (string.IsNullOrEmpty(target)) continue;
                    string resolved = OoxmlUtils.ResolveRelTarget(sourcePart, target);
                    if (normTargets.Contains(resolved))
                    {
                        rel.Remove();
                        changed = true;
                    }
                }
                if (!changed) continue;
                if (doc.Root.Elements().Any(e => e.Name.LocalName == "Relationship"))
                    Set(path, OoxmlUtils.SerializeXml(doc));
                else
                    Delete(path);
            }
        }

        public void RewriteRelsTarget(string oldPart, string newPart)
        {
            string oldNorm = oldPart.TrimStart('/');
            foreach (var path in ListPaths())
            {
                if (!path.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)) continue;
                string sourcePart = OoxmlUtils.RelsPathToSource(path);
                var doc = OoxmlUtils.ParseXml(Get(path));
                if (doc.Root == null) continue;
                bool changed = false;
                foreach (var rel in doc.Root.Elements())
                {
                    if (rel.Name.LocalName != "Relationship") continue;
                    if (string.Equals((string?)rel.Attribute("TargetMode"), "External", StringComparison.OrdinalIgnoreCase)) continue;
                    string target = (string?)rel.Attribute("Target") ?? "";
                    if (string.IsNullOrEmpty(target)) continue;
                    string resolved = OoxmlUtils.ResolveRelTarget(sourcePart, target);
                    if (resolved.Equals(oldNorm, StringComparison.OrdinalIgnoreCase))
                    {
                        rel.SetAttributeValue("Target", OoxmlUtils.MakeRelativeTarget(sourcePart, newPart));
                        changed = true;
                    }
                }
                if (changed) Set(path, OoxmlUtils.SerializeXml(doc));
            }
        }

        public HashSet<string> GetAllReferencedTargets()
        {
            var refs = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var path in ListPaths())
            {
                if (!path.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)) continue;
                string sourcePart = OoxmlUtils.RelsPathToSource(path);
                try
                {
                    var rels = OoxmlUtils.ParseRels(Get(path));
                    foreach (var (_, (_, target, mode)) in rels)
                    {
                        if (string.Equals(mode, "External", StringComparison.OrdinalIgnoreCase) || string.IsNullOrEmpty(target))
                            continue;
                        refs.Add(OoxmlUtils.ResolveRelTarget(sourcePart, target));
                    }
                }
                catch { }
            }
            return refs;
        }

        public void Save(string outputPath)
        {
            string? dir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
            if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);
            string tmpPath = outputPath + ".tmp_excel_doctor";

            try
            {
                using (var fs = new FileStream(tmpPath, FileMode.Create, FileAccess.Write, FileShare.None, 131072))
                using (var zout = new ZipArchive(fs, ZipArchiveMode.Create))
                {
                    var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    foreach (var name in _order)
                    {
                        if (_files.TryGetValue(name, out var data) && seen.Add(name))
                        {
                            var entry = zout.CreateEntry(_canonicalNames[name], CompressionLevel.Optimal);
                            using var es = entry.Open();
                            es.Write(data, 0, data.Length);
                        }
                    }
                    foreach (var kv in _canonicalNames)
                    {
                        if (seen.Add(kv.Key) && _files.TryGetValue(kv.Key, out var data))
                        {
                            var entry = zout.CreateEntry(kv.Value, CompressionLevel.Optimal);
                            using var es = entry.Open();
                            es.Write(data, 0, data.Length);
                        }
                    }
                }
                File.Move(tmpPath, outputPath, overwrite: true);
            }
            finally
            {
                if (File.Exists(tmpPath))
                {
                    try { File.Delete(tmpPath); } catch { }
                }
            }
        }
    }

    private static List<(string Name, string XmlPath)> GetSheetList(OoxmlPackage pkg)
    {
        var list = new List<(string, string)>();
        if (!pkg.Has("xl/workbook.xml")) return list;
        var wbDoc = OoxmlUtils.ParseXml(pkg.Get("xl/workbook.xml"));
        if (wbDoc.Root == null) return list;
        string relsPath = OoxmlUtils.GetRelsPath("xl/workbook.xml");
        var rels = pkg.Has(relsPath) ? OoxmlUtils.ParseRels(pkg.Get(relsPath)) : new();

        foreach (var el in wbDoc.Root.Descendants())
        {
            if (el.Name.LocalName != "sheet") continue;
            string name = (string?)el.Attribute("name") ?? "Sheet";
            string rid = (string?)el.Attribute(OoxmlUtils.NsRelDoc + "id") ?? "";
            if (rels.TryGetValue(rid, out var rel))
            {
                string target = OoxmlUtils.ResolveRelTarget("xl/workbook.xml", rel.Target);
                if (pkg.Has(target)) list.Add((name, target));
            }
        }
        return list;
    }

    private static (byte[] Data, int Removed, bool HasRemaining) CleanVml(byte[] vmlBytes, bool removeNotes)
    {
        var doc = OoxmlUtils.ParseXml(vmlBytes);
        if (doc.Root == null) return (vmlBytes, 0, false);
        int removed = 0, remaining = 0;

        foreach (var el in doc.Root.Elements().ToList())
        {
            if (el.Name.LocalName != "shape") continue;
            bool isNote = el.Descendants().Any(d =>
                d.Name.LocalName == "ClientData" &&
                string.Equals((string?)d.Attribute("ObjectType"), "note", StringComparison.OrdinalIgnoreCase));

            if (!isNote)
            {
                isNote = el.Attributes().Any(a => a.Name.LocalName == "spt" && a.Value == "202");
            }

            bool shouldRemove = removeNotes ? isNote : !isNote;
            if (shouldRemove)
            {
                el.Remove();
                removed++;
            }
            else
            {
                remaining++;
            }
        }
        return (OoxmlUtils.SerializeXml(doc), removed, remaining > 0);
    }

    private static void CleanDrawingsAndObjects(
        OoxmlPackage pkg,
        List<(string Name, string XmlPath)> targetSheets,
        CleanOptions opts,
        CleanStats stats,
        List<string> logs)
    {
        var deletedParts = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        foreach (var (_, sheetPath) in targetSheets)
        {
            var sheetDoc = OoxmlUtils.ParseXml(pkg.Get(sheetPath));
            var sheetRoot = sheetDoc.Root;
            if (sheetRoot == null) continue;

            string relsPath = OoxmlUtils.GetRelsPath(sheetPath);
            var rels = pkg.Has(relsPath) ? OoxmlUtils.ParseRels(pkg.Get(relsPath)) : new();
            var ridsToRemove = new HashSet<string>(StringComparer.Ordinal);
            bool sheetModified = false;

            // 1. Drawings / Shapes / Phantom Objects
            if (opts.RemoveAllDrawings || opts.RemoveAllShapes || opts.RemovePhantomObjects)
            {
                foreach (var el in sheetRoot.Elements().ToList())
                {
                    if (el.Name.LocalName != "drawing") continue;
                    string rid = (string?)el.Attribute(OoxmlUtils.NsRelDoc + "id") ?? "";
                    if (!rels.TryGetValue(rid, out var rel)) continue;
                    string drawingPath = OoxmlUtils.ResolveRelTarget(sheetPath, rel.Target);
                    if (!pkg.Has(drawingPath)) continue;

                    if (opts.RemoveAllDrawings)
                    {
                        el.Remove();
                        ridsToRemove.Add(rid);
                        sheetModified = true;
                        stats.DrawingsRemoved++;
                    }
                    else
                    {
                        var dDoc = OoxmlUtils.ParseXml(pkg.Get(drawingPath));
                        if (dDoc.Root == null) continue;
                        bool dChanged = false;
                        int remainingAnchors = 0;

                        foreach (var anchor in dDoc.Root.Elements().ToList())
                        {
                            if (anchor.Name.LocalName is not ("twoCellAnchor" or "oneCellAnchor" or "absoluteAnchor"))
                                continue;

                            bool hasPic = anchor.Elements().Any(c => c.Name.LocalName == "pic");
                            bool hasChart = anchor.Elements().Any(c => c.Name.LocalName == "graphicFrame" && OoxmlUtils.IsChartGraphicFrame(c));
                            bool hasShape = anchor.Elements().Any(c =>
                                c.Name.LocalName is "sp" or "cxnSp" or "grpSp" ||
                                (c.Name.LocalName == "graphicFrame" && !OoxmlUtils.IsChartGraphicFrame(c)));

                            bool removeThis = false;
                            if (opts.RemoveAllShapes && hasShape && !hasPic && !hasChart)
                            {
                                removeThis = true;
                                stats.ShapesRemoved++;
                            }
                            else if (opts.RemovePhantomObjects && !hasChart && OoxmlUtils.IsAnchorPhantom(anchor))
                            {
                                removeThis = true;
                                stats.PhantomObjectsRemoved++;
                            }

                            if (removeThis)
                            {
                                anchor.Remove();
                                dChanged = true;
                            }
                            else
                            {
                                remainingAnchors++;
                            }
                        }

                        if (dChanged)
                        {
                            if (remainingAnchors == 0)
                            {
                                el.Remove();
                                ridsToRemove.Add(rid);
                                sheetModified = true;
                                stats.DrawingsRemoved++;
                            }
                            else
                            {
                                pkg.Set(drawingPath, OoxmlUtils.SerializeXml(dDoc));
                                string dRelsPath = OoxmlUtils.GetRelsPath(drawingPath);
                                if (pkg.Has(dRelsPath))
                                {
                                    var usedDRids = new HashSet<string>(StringComparer.Ordinal);
                                    foreach (var desc in dDoc.Root.Descendants())
                                        foreach (var attr in desc.Attributes())
                                            if (attr.Name.Namespace == OoxmlUtils.NsRelDoc)
                                                usedDRids.Add(attr.Value);

                                    var dRels = OoxmlUtils.ParseRels(pkg.Get(dRelsPath));
                                    var deadRids = dRels.Keys.Where(k => !usedDRids.Contains(k)).ToHashSet(StringComparer.Ordinal);
                                    if (deadRids.Count > 0)
                                        pkg.RemoveRelsByIds(drawingPath, deadRids);
                                }
                            }
                        }
                    }
                }
            }

            // 2. Form Controls & ActiveX
            if (opts.RemoveFormAndActiveX || opts.RemoveAllDrawings)
            {
                foreach (var el in sheetRoot.Elements().ToList())
                {
                    if (el.Name.LocalName == "controls")
                    {
                        foreach (var desc in el.Descendants())
                        {
                            if (desc.Name.LocalName == "control") stats.ControlsRemoved++;
                            foreach (var attr in desc.Attributes())
                                if (attr.Name.Namespace == OoxmlUtils.NsRelDoc)
                                    ridsToRemove.Add(attr.Value);
                        }
                        el.Remove();
                        sheetModified = true;
                    }
                    else if (el.Name.LocalName == "legacyDrawing")
                    {
                        string rid = (string?)el.Attribute(OoxmlUtils.NsRelDoc + "id") ?? "";
                        if (rels.TryGetValue(rid, out var rel))
                        {
                            string vmlPath = OoxmlUtils.ResolveRelTarget(sheetPath, rel.Target);
                            if (pkg.Has(vmlPath))
                            {
                                var (newVml, remCnt, hasRem) = CleanVml(pkg.Get(vmlPath), removeNotes: false);
                                if (remCnt > 0)
                                {
                                    stats.ControlsRemoved += remCnt;
                                    if (hasRem && !opts.RemoveComments)
                                        pkg.Set(vmlPath, newVml);
                                    else
                                    {
                                        el.Remove();
                                        ridsToRemove.Add(rid);
                                        sheetModified = true;
                                    }
                                }
                            }
                        }
                    }
                }
            }

            // 3. OLE Embeddings
            if (opts.RemoveOleEmbeddings)
            {
                foreach (var el in sheetRoot.Elements().ToList())
                {
                    if (el.Name.LocalName != "oleObjects") continue;
                    foreach (var desc in el.Descendants())
                    {
                        if (desc.Name.LocalName == "oleObject") stats.OleRemoved++;
                        foreach (var attr in desc.Attributes())
                            if (attr.Name.Namespace == OoxmlUtils.NsRelDoc)
                                ridsToRemove.Add(attr.Value);
                    }
                    el.Remove();
                    sheetModified = true;
                }
            }

            // 4. Comments
            if (opts.RemoveComments)
            {
                foreach (var (rid, (rType, target, mode)) in rels)
                {
                    if (string.Equals(mode, "External", StringComparison.OrdinalIgnoreCase)) continue;
                    if (!rType.Contains("comments", StringComparison.OrdinalIgnoreCase)) continue;
                    string cPath = OoxmlUtils.ResolveRelTarget(sheetPath, target);
                    ridsToRemove.Add(rid);
                    if (pkg.Has(cPath))
                    {
                        try
                        {
                            var cDoc = OoxmlUtils.ParseXml(pkg.Get(cPath));
                            if (cDoc.Root != null)
                                stats.CommentsRemoved += cDoc.Root.Descendants()
                                    .Count(x => x.Name.LocalName is "comment" or "threadedComment");
                        }
                        catch { }
                        deletedParts.Add(cPath);
                    }
                }
                foreach (var el in sheetRoot.Elements().ToList())
                {
                    if (el.Name.LocalName != "legacyDrawing") continue;
                    string rid = (string?)el.Attribute(OoxmlUtils.NsRelDoc + "id") ?? "";
                    if (!ridsToRemove.Contains(rid) && rels.TryGetValue(rid, out var rel))
                    {
                        string vmlPath = OoxmlUtils.ResolveRelTarget(sheetPath, rel.Target);
                        if (pkg.Has(vmlPath))
                        {
                            var (newVml, remCnt, hasRem) = CleanVml(pkg.Get(vmlPath), removeNotes: true);
                            if (remCnt > 0)
                            {
                                if (hasRem) pkg.Set(vmlPath, newVml);
                                else
                                {
                                    el.Remove();
                                    ridsToRemove.Add(rid);
                                    sheetModified = true;
                                }
                            }
                        }
                    }
                }
            }

            if (sheetModified) pkg.Set(sheetPath, OoxmlUtils.SerializeXml(sheetDoc));
            if (ridsToRemove.Count > 0) pkg.RemoveRelsByIds(sheetPath, ridsToRemove);
        }

        foreach (var part in deletedParts)
        {
            pkg.Delete(part);
            pkg.RemoveContentTypeOverride(part);
        }

        CleanupOrphanParts(pkg, opts);

        if (stats.PhantomObjectsRemoved > 0)
            logs.Add($"• Đã xóa {stats.PhantomObjectsRemoved:N0} Object/Shape ẩn hoặc kích thước 0x0.");
        if (stats.ShapesRemoved > 0)
            logs.Add($"• Đã xóa {stats.ShapesRemoved:N0} Shapes/Objects (giữ nguyên hình ảnh & biểu đồ).");
        if (stats.DrawingsRemoved > 0)
            logs.Add($"• Đã gỡ bỏ {stats.DrawingsRemoved:N0} lớp Drawing khỏi worksheet.");
        if (stats.ControlsRemoved > 0)
            logs.Add($"• Đã xóa {stats.ControlsRemoved:N0} Form Controls / ActiveX.");
        if (stats.OleRemoved > 0)
            logs.Add($"• Đã xóa {stats.OleRemoved:N0} đối tượng nhúng OLE.");
        if (stats.CommentsRemoved > 0)
            logs.Add($"• Đã xóa {stats.CommentsRemoved:N0} Comments / Notes.");
    }

    private static void CleanupOrphanParts(OoxmlPackage pkg, CleanOptions opts)
    {
        var prefixes = new List<string> { "xl/drawings/", "xl/ctrlprops/", "xl/activex/", "xl/media/", "xl/embeddings/" };
        if (opts.RemoveComments)
        {
            prefixes.Add("xl/comments");
            prefixes.Add("xl/threadedcomments/");
            prefixes.Add("xl/persons/");
        }

        for (int pass = 0; pass < 4; pass++)
        {
            var referenced = pkg.GetAllReferencedTargets();
            bool removedAny = false;
            foreach (var path in pkg.ListPaths())
            {
                if (path.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)) continue;
                string low = path.ToLowerInvariant();
                if (!prefixes.Any(p => low.StartsWith(p))) continue;
                if (!referenced.Contains(path))
                {
                    pkg.Delete(path);
                    pkg.RemoveContentTypeOverride(path);
                    string rp = OoxmlUtils.GetRelsPath(path);
                    if (pkg.Has(rp)) pkg.Delete(rp);
                    removedAny = true;
                }
            }
            if (!removedAny) break;
        }
    }

    private static void CompressImages(OoxmlPackage pkg, CleanOptions opts, CleanStats stats, List<string> logs)
    {
        if (!opts.CompressImages) return;

        var mediaPaths = pkg.ListPaths()
            .Where(p => p.StartsWith("xl/media/", StringComparison.OrdinalIgnoreCase) &&
                        SupportedImageExts.Contains(Path.GetExtension(p)))
            .ToList();
        if (mediaPaths.Count == 0) return;

        // Nén song song nhiều ảnh cùng lúc trên tất cả nhân CPU!
        var results = new (string Path, string OldExt, string NewExt, byte[] Data, int Saved)?[mediaPaths.Count];
        System.Threading.Tasks.Parallel.For(0, mediaPaths.Count, i =>
        {
            string path = mediaPaths[i];
            string extLow = Path.GetExtension(path).ToLowerInvariant();
            byte[] orig = pkg.Get(path);
            if (ImageCompressor.TryCompress(
                orig, extLow, opts.ImageMaxDimension, opts.ImageJpegQuality, opts.ConvertOpaquePngToJpeg,
                out byte[] compressed, out string newExt))
            {
                results[i] = (path, extLow, newExt, compressed, orig.Length - compressed.Length);
            }
        });

        var existingSet = new HashSet<string>(pkg.ListPaths(), StringComparer.OrdinalIgnoreCase);
        foreach (var item in results)
        {
            if (item == null) continue;
            var (path, extLow, newExt, compressed, saved) = item.Value;
            stats.ImagesCompressed++;
            stats.ImagesBytesSaved += saved;

            if (!newExt.Equals(extLow, StringComparison.OrdinalIgnoreCase))
            {
                string baseNoExt = path[..^extLow.Length];
                string candidate = baseNoExt + newExt;
                int counter = 1;
                while (existingSet.Contains(candidate))
                {
                    candidate = $"{baseNoExt}_opt{counter}{newExt}";
                    counter++;
                }

                pkg.Delete(path);
                pkg.Set(candidate, compressed);
                existingSet.Add(candidate);
                pkg.RewriteRelsTarget(path, candidate);
                pkg.RemoveContentTypeOverride(path);

                string extKey = newExt.TrimStart('.');
                if (ImageMimeByExt.TryGetValue(extKey, out var mime))
                    pkg.EnsureContentTypeDefault(extKey, mime);

                if (newExt is ".jpg" or ".jpeg")
                    stats.ImagesConvertedToJpeg++;
            }
            else
            {
                pkg.Set(path, compressed);
            }
        }

        if (stats.ImagesCompressed > 0)
        {
            logs.Add(
                $"• Đã nén {stats.ImagesCompressed} hình ảnh, tiết kiệm {OoxmlUtils.FormatSize(stats.ImagesBytesSaved)} " +
                $"(trong đó {stats.ImagesConvertedToJpeg} ảnh chuyển sang JPEG).");
        }
    }

    private static (int MaxR, int MaxC) GetSheetTableBounds(OoxmlPackage pkg, string sheetPath)
    {
        int maxR = 0, maxC = 0;
        string relsPath = OoxmlUtils.GetRelsPath(sheetPath);
        if (!pkg.Has(relsPath)) return (0, 0);

        var rels = OoxmlUtils.ParseRels(pkg.Get(relsPath));
        foreach (var (_, (rType, target, mode)) in rels)
        {
            if (string.Equals(mode, "External", StringComparison.OrdinalIgnoreCase)) continue;
            if (!rType.EndsWith("/table", StringComparison.OrdinalIgnoreCase)) continue;
            string tPath = OoxmlUtils.ResolveRelTarget(sheetPath, target);
            if (!pkg.Has(tPath)) continue;
            try
            {
                var tDoc = OoxmlUtils.ParseXml(pkg.Get(tPath));
                string? tref = (string?)tDoc.Root?.Attribute("ref");
                if (OoxmlUtils.TryParseRangeRef(tref, out _, out _, out int r2, out int c2))
                {
                    if (r2 > maxR) maxR = r2;
                    if (c2 > maxC) maxC = c2;
                }
            }
            catch { }
        }
        return (maxR, maxC);
    }

    private static void TrimExcessCells(
        OoxmlPackage pkg,
        List<(string Name, string XmlPath)> targetSheets,
        CleanOptions opts,
        CleanStats stats,
        List<string> logs)
    {
        if (!opts.TrimExcessCells) return;

        foreach (var (_, sheetPath) in targetSheets)
        {
            var doc = OoxmlUtils.ParseXml(pkg.Get(sheetPath));
            var root = doc.Root;
            if (root == null) continue;

            XElement? sheetData = null, dimensionEl = null, colsEl = null, mergeCellsEl = null, autoFilterEl = null;
            foreach (var ch in root.Elements())
            {
                switch (ch.Name.LocalName)
                {
                    case "sheetData": sheetData = ch; break;
                    case "dimension": dimensionEl = ch; break;
                    case "cols": colsEl = ch; break;
                    case "mergeCells": mergeCellsEl = ch; break;
                    case "autoFilter": autoFilterEl = ch; break;
                }
            }
            if (sheetData == null) continue;

            var (maxR, maxC) = GetSheetTableBounds(pkg, sheetPath);
            int minR = int.MaxValue, minC = int.MaxValue;
            bool hasData = maxR > 0 && maxC > 0;

            int rowFallback = 0;
            foreach (var row in sheetData.Elements())
            {
                if (row.Name.LocalName != "row") continue;
                rowFallback++;
                int rNum = int.TryParse((string?)row.Attribute("r"), out int pr) ? pr : rowFallback;
                int cFallback = 0;
                foreach (var c in row.Elements())
                {
                    if (c.Name.LocalName != "c") continue;
                    cFallback++;
                    int cr = rNum, cc = cFallback;
                    if (OoxmlUtils.TryParseCellRef((string?)c.Attribute("r"), out int pcr, out int pcc))
                    {
                        cr = pcr;
                        cc = pcc;
                    }

                    bool hasContent = CellHasContent(c);
                    if (hasContent)
                    {
                        hasData = true;
                        if (cr > maxR) maxR = cr;
                        if (cc > maxC) maxC = cc;
                        if (cr < minR) minR = cr;
                        if (cc < minC) minC = cc;
                    }
                }
            }

            int keepR = maxR, keepC = maxC;
            if (mergeCellsEl != null)
            {
                int keptMerges = 0;
                foreach (var mc in mergeCellsEl.Elements().ToList())
                {
                    if (mc.Name.LocalName != "mergeCell") continue;
                    if (!OoxmlUtils.TryParseRangeRef((string?)mc.Attribute("ref"), out int mr1, out int mc1, out int mr2, out int mc2))
                        continue;
                    if (hasData && mr1 <= maxR && mc1 <= maxC)
                    {
                        if (mr2 > keepR) keepR = mr2;
                        if (mc2 > keepC) keepC = mc2;
                        keptMerges++;
                    }
                    else
                    {
                        mc.Remove();
                    }
                }
                if (keptMerges == 0) mergeCellsEl.Remove();
                else mergeCellsEl.SetAttributeValue("count", keptMerges.ToString());
            }

            int rowsRemovedHere = 0, cellsRemovedHere = 0;
            rowFallback = 0;
            foreach (var row in sheetData.Elements().ToList())
            {
                if (row.Name.LocalName != "row") continue;
                rowFallback++;
                int rNum = int.TryParse((string?)row.Attribute("r"), out int pr) ? pr : rowFallback;

                if (!hasData || rNum > keepR)
                {
                    cellsRemovedHere += row.Elements().Count(c => c.Name.LocalName == "c");
                    row.Remove();
                    rowsRemovedHere++;
                    continue;
                }

                bool rowChanged = false;
                int cFallback = 0;
                foreach (var c in row.Elements().ToList())
                {
                    if (c.Name.LocalName != "c") continue;
                    cFallback++;
                    int cc = OoxmlUtils.TryParseCellRef((string?)c.Attribute("r"), out _, out int pcc) ? pcc : cFallback;
                    if (cc > keepC && !CellHasContent(c))
                    {
                        c.Remove();
                        cellsRemovedHere++;
                        rowChanged = true;
                    }
                }
                if (rowChanged) row.Attribute("spans")?.Remove();
            }

            bool colsChanged = false;
            if (colsEl != null)
            {
                int colLimit = Math.Max(keepC, 1);
                foreach (var col in colsEl.Elements().ToList())
                {
                    if (col.Name.LocalName != "col") continue;
                    if (!int.TryParse((string?)col.Attribute("min"), out int cmin) ||
                        !int.TryParse((string?)col.Attribute("max"), out int cmax))
                        continue;
                    if (cmin > colLimit)
                    {
                        col.Remove();
                        colsChanged = true;
                    }
                    else if (cmax > colLimit && cmax >= 500)
                    {
                        col.SetAttributeValue("max", Math.Max(cmin, colLimit).ToString());
                        colsChanged = true;
                    }
                }
                if (!colsEl.Elements().Any(c => c.Name.LocalName == "col"))
                {
                    colsEl.Remove();
                    colsChanged = true;
                }
            }

            bool dimChanged = false;
            if (dimensionEl != null)
            {
                string newDim = hasData
                    ? $"{OoxmlUtils.IndexToCol(minC < int.MaxValue ? Math.Min(minC, keepC) : 1)}{(minR < int.MaxValue ? Math.Min(minR, keepR) : 1)}:{OoxmlUtils.IndexToCol(keepC)}{keepR}"
                    : "A1";
                if ((string?)dimensionEl.Attribute("ref") != newDim)
                {
                    dimensionEl.SetAttributeValue("ref", newDim);
                    dimChanged = true;
                }
            }

            if (autoFilterEl != null && hasData &&
                OoxmlUtils.TryParseRangeRef((string?)autoFilterEl.Attribute("ref"), out int ar1, out int ac1, out int ar2, out int ac2))
            {
                if (ar2 > keepR || ac2 > keepC)
                {
                    int newAr2 = Math.Max(ar1, Math.Min(ar2, keepR));
                    int newAc2 = Math.Max(ac1, Math.Min(ac2, keepC));
                    autoFilterEl.SetAttributeValue("ref", $"{OoxmlUtils.IndexToCol(ac1)}{ar1}:{OoxmlUtils.IndexToCol(newAc2)}{newAr2}");
                    dimChanged = true;
                }
            }

            if (rowsRemovedHere > 0 || cellsRemovedHere > 0 || colsChanged || dimChanged)
            {
                pkg.Set(sheetPath, OoxmlUtils.SerializeXml(doc));
                stats.ExcessRowsRemoved += rowsRemovedHere;
                stats.ExcessCellsRemoved += cellsRemovedHere;
            }
        }

        if (stats.ExcessRowsRemoved > 0 || stats.ExcessCellsRemoved > 0)
        {
            logs.Add(
                $"• Đã cắt gọn vùng định dạng thừa: xóa {stats.ExcessRowsRemoved:N0} dòng trống và " +
                $"{stats.ExcessCellsRemoved:N0} ô trống dư thừa.");
        }
    }

    private static bool CellHasContent(XElement c)
    {
        foreach (var sub in c.Elements())
        {
            string ln = sub.Name.LocalName;
            if (ln is "f" or "is") return true;
            if (ln == "v" && !string.IsNullOrEmpty(sub.Value)) return true;
        }
        return false;
    }

    private static void CleanUnusedStyles(OoxmlPackage pkg, CleanOptions opts, CleanStats stats, List<string> logs)
    {
        if (!opts.CleanUnusedStyles || !pkg.Has("xl/styles.xml")) return;

        var stylesDoc = OoxmlUtils.ParseXml(pkg.Get("xl/styles.xml"));
        var root = stylesDoc.Root;
        if (root == null) return;

        XElement? cellXfs = root.Elements().FirstOrDefault(e => e.Name.LocalName == "cellXfs");
        XElement? cellStyles = root.Elements().FirstOrDefault(e => e.Name.LocalName == "cellStyles");
        if (cellXfs == null) return;

        var xfList = cellXfs.Elements().Where(e => e.Name.LocalName == "xf").ToList();
        int origCount = xfList.Count;
        stats.StylesBefore = origCount;
        stats.StylesAfter = origCount;
        if (origCount <= 1) return;

        var allSheets = GetSheetList(pkg);
        var usedIndices = new HashSet<int> { 0 };
        var sheetDocs = new Dictionary<string, XDocument>(StringComparer.OrdinalIgnoreCase);

        foreach (var (_, sPath) in allSheets)
        {
            var sDoc = OoxmlUtils.ParseXml(pkg.Get(sPath));
            sheetDocs[sPath] = sDoc;
            if (sDoc.Root == null) continue;
            foreach (var el in sDoc.Root.Descendants())
            {
                string ln = el.Name.LocalName;
                if (ln is "c" or "row")
                {
                    if (int.TryParse((string?)el.Attribute("s"), out int idx) && idx >= 0 && idx < origCount)
                        usedIndices.Add(idx);
                }
                else if (ln == "col")
                {
                    if (int.TryParse((string?)el.Attribute("style"), out int idx) && idx >= 0 && idx < origCount)
                        usedIndices.Add(idx);
                }
            }
        }

        var newXfs = new List<XElement>();
        var sigToNewIdx = new Dictionary<string, int>(StringComparer.Ordinal);
        var oldToNew = new Dictionary<int, int>();

        foreach (int oldIdx in usedIndices.OrderBy(i => i))
        {
            var xf = xfList[oldIdx];
            string sig = xf.ToString(SaveOptions.DisableFormatting);
            if (oldIdx == 0)
            {
                newXfs.Add(new XElement(xf));
                sigToNewIdx[sig] = 0;
                oldToNew[0] = 0;
            }
            else if (sigToNewIdx.TryGetValue(sig, out int existingIdx))
            {
                oldToNew[oldIdx] = existingIdx;
            }
            else
            {
                int newIdx = newXfs.Count;
                newXfs.Add(new XElement(xf));
                sigToNewIdx[sig] = newIdx;
                oldToNew[oldIdx] = newIdx;
            }
        }

        bool changed = newXfs.Count < origCount;
        if (changed)
        {
            cellXfs.RemoveNodes();
            foreach (var xf in newXfs) cellXfs.Add(xf);
            cellXfs.SetAttributeValue("count", newXfs.Count.ToString());
            stats.StylesAfter = newXfs.Count;

            foreach (var (sPath, sDoc) in sheetDocs)
            {
                if (sDoc.Root == null) continue;
                bool mod = false;
                foreach (var el in sDoc.Root.Descendants())
                {
                    string ln = el.Name.LocalName;
                    if (ln is "c" or "row")
                    {
                        var attr = el.Attribute("s");
                        if (attr != null && int.TryParse(attr.Value, out int oldI))
                        {
                            int newI = oldToNew.GetValueOrDefault(oldI, 0);
                            if (newI != oldI) { attr.Value = newI.ToString(); mod = true; }
                        }
                    }
                    else if (ln == "col")
                    {
                        var attr = el.Attribute("style");
                        if (attr != null && int.TryParse(attr.Value, out int oldI))
                        {
                            int newI = oldToNew.GetValueOrDefault(oldI, 0);
                            if (newI != oldI) { attr.Value = newI.ToString(); mod = true; }
                        }
                    }
                }
                if (mod) pkg.Set(sPath, OoxmlUtils.SerializeXml(sDoc));
            }
        }

        if (cellStyles != null)
        {
            var usedXfIds = new HashSet<string>(StringComparer.Ordinal) { "0" };
            foreach (var xf in changed ? newXfs : xfList)
            {
                string? xfid = (string?)xf.Attribute("xfId");
                if (xfid != null) usedXfIds.Add(xfid);
            }

            var csList = cellStyles.Elements().Where(e => e.Name.LocalName == "cellStyle").ToList();
            if (csList.Count > 50)
            {
                var kept = csList.Where(cs =>
                    (string?)cs.Attribute("builtinId") == "0" ||
                    usedXfIds.Contains((string?)cs.Attribute("xfId") ?? "")).ToList();
                if (kept.Count > 0 && kept.Count < csList.Count)
                {
                    foreach (var cs in csList) cs.Remove();
                    foreach (var cs in kept) cellStyles.Add(cs);
                    cellStyles.SetAttributeValue("count", kept.Count.ToString());
                    changed = true;
                }
            }
        }

        if (changed)
        {
            pkg.Set("xl/styles.xml", OoxmlUtils.SerializeXml(stylesDoc));
            logs.Add($"• Đã tối ưu Styles: giảm từ {stats.StylesBefore:N0} xuống {stats.StylesAfter:N0} cellXfs.");
        }
    }

    private static void CleanSharedStrings(OoxmlPackage pkg, CleanOptions opts, CleanStats stats, List<string> logs)
    {
        if (!opts.CleanSharedStrings || !pkg.Has("xl/sharedStrings.xml")) return;

        var ssDoc = OoxmlUtils.ParseXml(pkg.Get("xl/sharedStrings.xml"));
        var root = ssDoc.Root;
        if (root == null) return;

        var siList = root.Elements().Where(e => e.Name.LocalName == "si").ToList();
        int origCount = siList.Count;
        stats.SharedStringsBefore = origCount;
        stats.SharedStringsAfter = origCount;
        if (origCount == 0) return;

        var allSheets = GetSheetList(pkg);
        var usedIndices = new HashSet<int>();
        int totalRefs = 0;
        var sheetDocs = new Dictionary<string, XDocument>(StringComparer.OrdinalIgnoreCase);

        foreach (var (_, sPath) in allSheets)
        {
            var sDoc = OoxmlUtils.ParseXml(pkg.Get(sPath));
            sheetDocs[sPath] = sDoc;
            if (sDoc.Root == null) continue;
            foreach (var c in sDoc.Root.Descendants())
            {
                if (c.Name.LocalName == "c" && (string?)c.Attribute("t") == "s")
                {
                    var v = c.Elements().FirstOrDefault(e => e.Name.LocalName == "v");
                    if (v != null && int.TryParse(v.Value.Trim(), out int idx) && idx >= 0 && idx < origCount)
                    {
                        usedIndices.Add(idx);
                        totalRefs++;
                    }
                }
            }
        }

        if (usedIndices.Count >= origCount) return;

        var oldToNew = new Dictionary<int, int>();
        var newSis = new List<XElement>(usedIndices.Count);
        foreach (int oldIdx in usedIndices.OrderBy(i => i))
        {
            oldToNew[oldIdx] = newSis.Count;
            newSis.Add(new XElement(siList[oldIdx]));
        }

        root.RemoveNodes();
        foreach (var si in newSis) root.Add(si);
        root.SetAttributeValue("count", totalRefs.ToString());
        root.SetAttributeValue("uniqueCount", newSis.Count.ToString());
        pkg.Set("xl/sharedStrings.xml", OoxmlUtils.SerializeXml(ssDoc));
        stats.SharedStringsAfter = newSis.Count;

        foreach (var (sPath, sDoc) in sheetDocs)
        {
            if (sDoc.Root == null) continue;
            bool mod = false;
            foreach (var c in sDoc.Root.Descendants())
            {
                if (c.Name.LocalName == "c" && (string?)c.Attribute("t") == "s")
                {
                    var v = c.Elements().FirstOrDefault(e => e.Name.LocalName == "v");
                    if (v != null && int.TryParse(v.Value.Trim(), out int oldIdx) &&
                        oldToNew.TryGetValue(oldIdx, out int newIdx) && newIdx != oldIdx)
                    {
                        v.Value = newIdx.ToString();
                        mod = true;
                    }
                }
            }
            if (mod) pkg.Set(sPath, OoxmlUtils.SerializeXml(sDoc));
        }

        logs.Add($"• Đã dọn dẹp SharedStrings: giảm từ {stats.SharedStringsBefore:N0} xuống {stats.SharedStringsAfter:N0} chuỗi.");
    }

    private static void CleanBrokenDefinedNames(OoxmlPackage pkg, CleanOptions opts, CleanStats stats, List<string> logs)
    {
        if (!opts.CleanBrokenNames || !pkg.Has("xl/workbook.xml")) return;

        var wbDoc = OoxmlUtils.ParseXml(pkg.Get("xl/workbook.xml"));
        if (wbDoc.Root == null) return;

        var containers = wbDoc.Root.Elements().Where(e => e.Name.LocalName == "definedNames").ToList();
        if (containers.Count == 0) return;

        int removed = 0;
        foreach (var container in containers)
        {
            foreach (var dn in container.Elements().ToList())
            {
                if (dn.Name.LocalName != "definedName") continue;
                if ((dn.Value ?? "").Contains("#REF!", StringComparison.Ordinal))
                {
                    dn.Remove();
                    removed++;
                }
            }
            if (!container.Elements().Any(e => e.Name.LocalName == "definedName"))
                container.Remove();
        }

        if (removed > 0)
        {
            pkg.Set("xl/workbook.xml", OoxmlUtils.SerializeXml(wbDoc));
            stats.BrokenNamesRemoved = removed;
            logs.Add($"• Đã xóa {removed:N0} Defined Names lỗi (#REF!).");
        }
    }

    private static void CleanSystemJunk(OoxmlPackage pkg, CleanOptions opts, CleanStats stats, List<string> logs)
    {
        if (opts.CleanPrinterSettings)
        {
            var psParts = pkg.ListPaths()
                .Where(p => p.StartsWith("xl/printersettings/", StringComparison.OrdinalIgnoreCase))
                .ToHashSet(StringComparer.OrdinalIgnoreCase);
            if (psParts.Count > 0)
            {
                foreach (var (_, sPath) in GetSheetList(pkg))
                {
                    string relsPath = OoxmlUtils.GetRelsPath(sPath);
                    if (!pkg.Has(relsPath)) continue;
                    var rels = OoxmlUtils.ParseRels(pkg.Get(relsPath));
                    var psRids = rels.Where(kv => kv.Value.Type.Contains("printersettings", StringComparison.OrdinalIgnoreCase))
                                     .Select(kv => kv.Key)
                                     .ToHashSet(StringComparer.Ordinal);
                    if (psRids.Count == 0) continue;

                    var sDoc = OoxmlUtils.ParseXml(pkg.Get(sPath));
                    bool mod = false;
                    if (sDoc.Root != null)
                    {
                        foreach (var el in sDoc.Root.Descendants())
                        {
                            if (el.Name.LocalName == "pageSetup")
                            {
                                var attr = el.Attribute(OoxmlUtils.NsRelDoc + "id");
                                if (attr != null && psRids.Contains(attr.Value))
                                {
                                    attr.Remove();
                                    mod = true;
                                }
                            }
                        }
                    }
                    if (mod) pkg.Set(sPath, OoxmlUtils.SerializeXml(sDoc));
                    pkg.RemoveRelsByIds(sPath, psRids);
                }

                pkg.RemoveRelsPointingTo(psParts);
                foreach (var p in psParts)
                {
                    pkg.Delete(p);
                    pkg.RemoveContentTypeOverride(p);
                }
                stats.PrinterSettingsRemoved = psParts.Count;
                logs.Add($"• Đã xóa {psParts.Count} file cấu hình máy in thừa (printerSettings).");
            }
        }

        if (opts.CleanCalcChain && pkg.Has("xl/calcChain.xml"))
        {
            pkg.Delete("xl/calcChain.xml");
            pkg.RemoveContentTypeOverride("xl/calcChain.xml");
            pkg.RemoveRelsPointingTo(new HashSet<string>(StringComparer.OrdinalIgnoreCase) { "xl/calcChain.xml" });
            stats.CalcChainRemoved = true;
            logs.Add("• Đã dọn dẹp calcChain.xml (Excel sẽ tự tái tạo sạch khi mở).");
        }

        if (opts.CleanCustomXml)
        {
            var cxml = pkg.ListPaths()
                .Where(p => p.StartsWith("customxml/", StringComparison.OrdinalIgnoreCase))
                .ToHashSet(StringComparer.OrdinalIgnoreCase);
            if (cxml.Count > 0)
            {
                pkg.RemoveRelsPointingTo(cxml);
                foreach (var p in cxml)
                {
                    pkg.Delete(p);
                    pkg.RemoveContentTypeOverride(p);
                }
                stats.CustomXmlRemoved = cxml.Count;
                logs.Add($"• Đã xóa {cxml.Count} file dữ liệu ẩn customXml.");
            }
        }
    }
}
