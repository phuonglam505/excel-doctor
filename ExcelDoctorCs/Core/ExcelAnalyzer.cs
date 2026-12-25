using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Xml;

namespace ExcelDoctor.Core;

public static class ExcelAnalyzer
{
    private static readonly HashSet<string> RasterExts = new(StringComparer.OrdinalIgnoreCase)
    {
        ".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff", ".gif", ".webp"
    };

    private static string CategorizeEntry(string name)
    {
        string low = name.ToLowerInvariant();
        if (low.StartsWith("xl/media/")) return "media";
        if (low.StartsWith("xl/worksheets/sheet") && low.EndsWith(".xml")) return "worksheets";
        if (low.StartsWith("xl/drawings/") || low.StartsWith("xl/ctrlprops/") || low.StartsWith("xl/activex/")) return "drawings";
        if (low.StartsWith("xl/embeddings/")) return "embeddings";
        if (low == "xl/styles.xml") return "styles";
        if (low == "xl/sharedstrings.xml") return "sharedStrings";
        if (low.StartsWith("xl/pivotcache/") || low.StartsWith("xl/pivottables/")) return "pivotCache";
        if (low.StartsWith("xl/printersettings/")) return "printerSettings";
        if (low.StartsWith("customxml/")) return "customXml";
        if (low.Contains("comment") && low.StartsWith("xl/")) return "comments";
        return "other";
    }

    private static byte[] ReadEntry(ZipArchiveEntry entry)
    {
        using var s = entry.Open();
        using var ms = new MemoryStream((int)Math.Min(entry.Length, int.MaxValue));
        s.CopyTo(ms);
        return ms.ToArray();
    }

    public static FileAnalysis Analyze(string filePath)
    {
        if (!File.Exists(filePath))
            throw new FileNotFoundException($"Không tìm thấy file: {filePath}");

        string ext = Path.GetExtension(filePath).ToLowerInvariant();
        if (ext is not (".xlsx" or ".xlsm" or ".xltx" or ".xltm"))
        {
            throw new InvalidOperationException(
                $"Định dạng '{ext}' chưa hỗ trợ trực tiếp. Vui lòng chọn file .xlsx hoặc .xlsm " +
                "(nếu là .xls/.xlsb, hãy mở bằng Excel và Save As sang .xlsx trước).");
        }

        // Đọc tuần tự 1 lần vào RAM (cực nhanh ngay cả trên ổ mạng LAN như X:\!)
        byte[] rawFile;
        using (var fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite, 131072))
        {
            rawFile = new byte[fs.Length];
            int offset = 0;
            while (offset < rawFile.Length)
            {
                int read = fs.Read(rawFile, offset, rawFile.Length - offset);
                if (read == 0) break;
                offset += read;
            }
        }

        // Phát hiện file mã hóa mật khẩu mở file (OLE2 Compound Binary header)
        if (rawFile.Length >= 8 && rawFile[0] == 0xD0 && rawFile[1] == 0xCF && rawFile[2] == 0x11 && rawFile[3] == 0xE0)
        {
            throw new InvalidOperationException(
                "File Excel này đang được đặt mật khẩu mở file (đã mã hóa) hoặc là file .xls cũ đổi đuôi.\n" +
                "Hãy mở bằng Microsoft Excel (nhập mật khẩu), tắt mật khẩu và Save As sang .xlsx trước khi tối ưu!");
        }

        var analysis = new FileAnalysis
        {
            FilePath = filePath,
            FileSizeBytes = rawFile.Length
        };

        string[] cats = { "media", "worksheets", "drawings", "embeddings", "styles", "sharedStrings", "pivotCache", "printerSettings", "customXml", "comments", "other" };
        foreach (var c in cats) analysis.CategorySizes[c] = 0;

        using var msZip = new MemoryStream(rawFile, writable: false);
        using var zip = new ZipArchive(msZip, ZipArchiveMode.Read);

        var entryMap = new Dictionary<string, ZipArchiveEntry>(StringComparer.OrdinalIgnoreCase);

        foreach (var entry in zip.Entries)
        {
            if (string.IsNullOrEmpty(entry.Name)) continue;
            string norm = entry.FullName.Replace('\\', '/');
            entryMap[norm] = entry;
            analysis.EntryCount++;
            analysis.UncompressedSizeBytes += entry.Length;

            string cat = CategorizeEntry(norm);
            analysis.CategorySizes[cat] = analysis.CategorySizes.GetValueOrDefault(cat) + entry.CompressedLength;

            string low = norm.ToLowerInvariant();
            if (low.StartsWith("xl/media/"))
            {
                string imgExt = Path.GetExtension(norm).ToLowerInvariant();
                var imgInfo = new ImageInfo
                {
                    Path = norm,
                    Filename = Path.GetFileName(norm),
                    Ext = imgExt,
                    SizeBytes = entry.Length
                };
                if (RasterExts.Contains(imgExt))
                {
                    if (ImageCompressor.TryInspectImageFast(ReadEntry(entry), out int w, out int h, out bool alpha))
                    {
                        imgInfo.Width = w;
                        imgInfo.Height = h;
                        imgInfo.HasAlpha = alpha;
                    }
                }
                analysis.Images.Add(imgInfo);
            }
            else if (low.StartsWith("xl/embeddings/")) analysis.EmbeddingCount++;
            else if (low.StartsWith("xl/activex/") && low.EndsWith(".xml")) analysis.ActiveXCount++;
            else if (low.StartsWith("xl/printersettings/")) analysis.PrinterSettingsCount++;
            else if (low.StartsWith("customxml/") && low.EndsWith(".xml") && !low.Contains("_rels")) analysis.CustomXmlCount++;
        }

        analysis.Images.Sort((a, b) => b.SizeBytes.CompareTo(a.SizeBytes));

        // styles.xml
        if (entryMap.TryGetValue("xl/styles.xml", out var stylesEntry))
        {
            try
            {
                using var s = stylesEntry.Open();
                using var xr = XmlReader.Create(s, new XmlReaderSettings { DtdProcessing = DtdProcessing.Ignore, CheckCharacters = false });
                bool inXfs = false, inCellStyles = false;
                while (xr.Read())
                {
                    if (xr.NodeType == XmlNodeType.Element)
                    {
                        string ln = xr.LocalName;
                        if (ln == "cellXfs") inXfs = !xr.IsEmptyElement;
                        else if (ln == "cellStyles") inCellStyles = !xr.IsEmptyElement;
                        else if (inXfs && ln == "xf") analysis.TotalStylesXf++;
                        else if (inCellStyles && ln == "cellStyle") analysis.TotalCellStyles++;
                    }
                    else if (xr.NodeType == XmlNodeType.EndElement)
                    {
                        if (xr.LocalName == "cellXfs") inXfs = false;
                        else if (xr.LocalName == "cellStyles") inCellStyles = false;
                    }
                }
            }
            catch { }
        }

        // workbook.xml (definedNames + sheets + hidden state)
        var sheetInfos = new List<(string Name, string XmlPath, string HiddenState)>();
        if (entryMap.TryGetValue("xl/workbook.xml", out var wbEntry))
        {
            try
            {
                var wbDoc = OoxmlUtils.ParseXml(ReadEntry(wbEntry));
                var wbRels = entryMap.TryGetValue(OoxmlUtils.GetRelsPath("xl/workbook.xml"), out var wbRelsEntry)
                    ? OoxmlUtils.ParseRels(ReadEntry(wbRelsEntry))
                    : new();

                if (wbDoc.Root != null)
                {
                    foreach (var el in wbDoc.Root.Descendants())
                    {
                        if (el.Name.LocalName == "definedName")
                        {
                            analysis.TotalDefinedNames++;
                            if ((el.Value ?? "").Contains("#REF!", StringComparison.Ordinal))
                                analysis.BrokenDefinedNames++;
                        }
                        else if (el.Name.LocalName == "sheet")
                        {
                            string sName = (string?)el.Attribute("name") ?? "Sheet";
                            string state = (string?)el.Attribute("state") ?? "";
                            string rid = (string?)el.Attribute(OoxmlUtils.NsRelDoc + "id") ?? "";
                            if (!string.IsNullOrEmpty(rid) && wbRels.TryGetValue(rid, out var rel))
                            {
                                string target = OoxmlUtils.ResolveRelTarget("xl/workbook.xml", rel.Target);
                                if (entryMap.ContainsKey(target))
                                    sheetInfos.Add((sName, target, state));
                            }
                        }
                    }
                }
            }
            catch { }
        }

        // sharedStrings.xml (chỉ đọc attribute gốc bằng XmlReader — tức thì!)
        if (entryMap.TryGetValue("xl/sharedStrings.xml", out var ssEntry))
        {
            try
            {
                using var s = ssEntry.Open();
                using var xr = XmlReader.Create(s, new XmlReaderSettings { DtdProcessing = DtdProcessing.Ignore, CheckCharacters = false });
                if (xr.MoveToContent() == XmlNodeType.Element)
                {
                    if (int.TryParse(xr.GetAttribute("uniqueCount"), out int uc))
                        analysis.SharedStringsCount = uc;
                    else
                    {
                        int cnt = 0;
                        while (xr.Read())
                            if (xr.NodeType == XmlNodeType.Element && xr.LocalName == "si") cnt++;
                        analysis.SharedStringsCount = cnt;
                    }
                }
            }
            catch { }
        }

        // Phân tích từng sheet bằng streaming XmlReader (cực nhanh, gần như 0 RAM!)
        foreach (var (sName, sPath, hState) in sheetInfos)
        {
            try
            {
                var sa = AnalyzeSheetStreaming(sName, sPath, hState, entryMap);
                analysis.Sheets.Add(sa);
            }
            catch
            {
                analysis.Sheets.Add(new SheetAnalysis { Name = sName, XmlPath = sPath, HiddenState = hState });
            }
        }

        BuildRecommendations(analysis);
        return analysis;
    }

    private static SheetAnalysis AnalyzeSheetStreaming(
        string name, string xmlPath, string hiddenState, Dictionary<string, ZipArchiveEntry> entryMap)
    {
        var entry = entryMap[xmlPath];
        var sa = new SheetAnalysis
        {
            Name = name,
            XmlPath = xmlPath,
            HiddenState = hiddenState,
            XmlSizeBytes = entry.Length
        };

        int maxDataRow = 0, maxDataCol = 0, rowCount = 0;
        var emptyCells = new List<(int Row, int Col)>(256);

        using (var s = entry.Open())
        using (var xr = XmlReader.Create(s, new XmlReaderSettings { DtdProcessing = DtdProcessing.Ignore, CheckCharacters = false }))
        {
            int curRowNum = 0;
            int colCounter = 0;
            bool inCell = false;
            int curCellRow = 0, curCellCol = 0;
            bool curCellHasContent = false;

            while (xr.Read())
            {
                if (xr.NodeType == XmlNodeType.Element)
                {
                    string ln = xr.LocalName;
                    if (ln == "dimension")
                    {
                        sa.DeclaredDimension = xr.GetAttribute("ref") ?? "";
                    }
                    else if (ln == "row")
                    {
                        rowCount++;
                        curRowNum = int.TryParse(xr.GetAttribute("r"), out int pr) ? pr : rowCount;
                        colCounter = 0;
                    }
                    else if (ln == "c")
                    {
                        colCounter++;
                        curCellRow = curRowNum;
                        curCellCol = colCounter;
                        if (OoxmlUtils.TryParseCellRef(xr.GetAttribute("r"), out int pr, out int pc))
                        {
                            curCellRow = pr;
                            curCellCol = pc;
                        }

                        if (xr.IsEmptyElement)
                        {
                            emptyCells.Add((curCellRow, curCellCol));
                            inCell = false;
                        }
                        else
                        {
                            inCell = true;
                            curCellHasContent = false;
                        }
                    }
                    else if (inCell)
                    {
                        if (ln is "f" or "is")
                        {
                            curCellHasContent = true;
                        }
                        else if (ln == "v" && !xr.IsEmptyElement)
                        {
                            string val = xr.ReadElementContentAsString();
                            if (!string.IsNullOrEmpty(val)) curCellHasContent = true;
                            // Sau ReadElementContentAsString reader đã đứng ở node tiếp theo; kiểm tra nếu là </c>
                            if (xr.NodeType == XmlNodeType.EndElement && xr.LocalName == "c")
                            {
                                inCell = false;
                                if (curCellHasContent)
                                {
                                    if (curCellRow > maxDataRow) maxDataRow = curCellRow;
                                    if (curCellCol > maxDataCol) maxDataCol = curCellCol;
                                }
                                else
                                {
                                    emptyCells.Add((curCellRow, curCellCol));
                                }
                            }
                        }
                    }
                    else if (ln == "control") sa.ControlCount++;
                    else if (ln == "oleObject") sa.OleCount++;
                }
                else if (xr.NodeType == XmlNodeType.EndElement && xr.LocalName == "c" && inCell)
                {
                    inCell = false;
                    if (curCellHasContent)
                    {
                        if (curCellRow > maxDataRow) maxDataRow = curCellRow;
                        if (curCellCol > maxDataCol) maxDataCol = curCellCol;
                    }
                    else
                    {
                        emptyCells.Add((curCellRow, curCellCol));
                    }
                }
            }
        }

        sa.ActualMaxRow = maxDataRow;
        sa.ActualMaxCol = maxDataCol;
        sa.TotalRowElements = rowCount;
        int excess = 0;
        for (int i = 0; i < emptyCells.Count; i++)
        {
            if (emptyCells[i].Row > maxDataRow || emptyCells[i].Col > maxDataCol) excess++;
        }
        sa.EmptyStyledCellsOutside = excess;

        string relsPath = OoxmlUtils.GetRelsPath(xmlPath);
        if (entryMap.TryGetValue(relsPath, out var relsEntry))
        {
            var rels = OoxmlUtils.ParseRels(ReadEntry(relsEntry));
            foreach (var (_, (rType, target, mode)) in rels)
            {
                if (string.Equals(mode, "External", StringComparison.OrdinalIgnoreCase)) continue;
                string resolved = OoxmlUtils.ResolveRelTarget(xmlPath, target);
                if (!entryMap.TryGetValue(resolved, out var targetEntry)) continue;

                string rtLow = rType.ToLowerInvariant();
                if (rtLow.EndsWith("/drawing"))
                {
                    InspectDrawing(ReadEntry(targetEntry), out int shapes, out int phantoms, out int pics);
                    sa.TotalShapes += shapes;
                    sa.PhantomShapes += phantoms;
                    sa.PictureCount += pics;
                }
                else if (rtLow.Contains("comments"))
                {
                    try
                    {
                        var cDoc = OoxmlUtils.ParseXml(ReadEntry(targetEntry));
                        if (cDoc.Root != null)
                        {
                            sa.CommentCount += cDoc.Root.Descendants()
                                .Count(el => el.Name.LocalName is "comment" or "threadedComment");
                        }
                    }
                    catch { }
                }
            }
        }

        return sa;
    }

    private static void InspectDrawing(byte[] data, out int totalShapes, out int phantomShapes, out int pictures)
    {
        totalShapes = phantomShapes = pictures = 0;
        var doc = OoxmlUtils.ParseXml(data);
        if (doc.Root == null) return;

        foreach (var anchor in doc.Root.Elements())
        {
            if (anchor.Name.LocalName is not ("twoCellAnchor" or "oneCellAnchor" or "absoluteAnchor"))
                continue;

            bool hasPic = false, hasShape = false, hasChart = false;
            foreach (var ch in anchor.Elements())
            {
                string ln = ch.Name.LocalName;
                if (ln == "pic") hasPic = true;
                else if (ln is "sp" or "cxnSp" or "grpSp") hasShape = true;
                else if (ln == "graphicFrame")
                {
                    if (OoxmlUtils.IsChartGraphicFrame(ch)) hasChart = true;
                    else hasShape = true;
                }
            }

            if (hasPic) pictures++;
            else if (hasShape && !hasChart) totalShapes++;

            if ((hasShape || hasPic) && !hasChart && OoxmlUtils.IsAnchorPhantom(anchor))
                phantomShapes++;
        }
    }

    private static void BuildRecommendations(FileAnalysis a)
    {
        long totalImgBytes = a.Images.Sum(i => i.SizeBytes);
        int totalPhantoms = a.Sheets.Sum(s => s.PhantomShapes);
        int totalShapes = a.Sheets.Sum(s => s.TotalShapes);
        int totalExcess = a.Sheets.Sum(s => s.EmptyStyledCellsOutside);
        int totalCtrls = a.Sheets.Sum(s => s.ControlCount);
        int hiddenSheets = a.Sheets.Count(s => !string.IsNullOrEmpty(s.HiddenState));

        bool heavyImages = a.Images.Count > 0 && (totalImgBytes > 300 * 1024 || a.Images.Any(i => i.SizeBytes > 200 * 1024));
        bool veryHeavyImages = totalImgBytes > 5L * 1024 * 1024;
        bool manyShapes = (totalShapes - totalPhantoms) >= 60;

        if (heavyImages)
            a.Recommendations.Add($"Hình ảnh (xl/media) nặng: {a.Images.Count} ảnh, tổng {OoxmlUtils.FormatSize(totalImgBytes)}. Nên bật Nén hình ảnh.");
        if (totalPhantoms > 0)
            a.Recommendations.Add($"Phát hiện {totalPhantoms:N0} Phantom Objects (ẩn hoặc kích thước 0x0). Nên xóa.");
        if (totalShapes - totalPhantoms >= 30)
            a.Recommendations.Add($"Phát hiện {totalShapes - totalPhantoms:N0} Shapes / Objects. Cân nhắc xóa nếu không cần.");
        if (totalExcess > 0)
            a.Recommendations.Add($"Phát hiện {totalExcess:N0} Ghost cells (ô trống có định dạng ngoài vùng dữ liệu). Nên cắt gọn.");
        if (a.TotalStylesXf > 300 || a.CategorySizes.GetValueOrDefault("styles") > 100 * 1024)
            a.Recommendations.Add($"styles.xml chứa {a.TotalStylesXf:N0} cellXfs ({a.TotalCellStyles:N0} cellStyles). Nên gộp & dọn Styles rác.");
        if (a.BrokenDefinedNames > 0)
            a.Recommendations.Add($"Phát hiện {a.BrokenDefinedNames:N0} Defined Names lỗi (#REF!). Nên xóa.");
        if (a.EmbeddingCount > 0)
            a.Recommendations.Add($"Phát hiện {a.EmbeddingCount} OLE Embeddings chiếm {OoxmlUtils.FormatSize(a.CategorySizes.GetValueOrDefault("embeddings"))}.");
        if (hiddenSheets > 0)
            a.Recommendations.Add($"Có {hiddenSheets} Worksheet đang bị ẩn (hidden / veryHidden). Có thể xem ở tab Chi tiết từng Sheet hoặc hiện lại ở tab Tiện ích Excel.");
        if (a.PrinterSettingsCount > 0)
            a.Recommendations.Add($"Có {a.PrinterSettingsCount} file printerSettings thừa. Nên dọn dẹp.");
        if (a.Recommendations.Count == 0)
            a.Recommendations.Add("File khá gọn gàng! Vẫn có thể nén tối ưu lại và làm mới calcChain.xml.");

        if (!heavyImages && !manyShapes && a.EmbeddingCount == 0)
        {
            a.RecommendedPreset = SmartPreset.Safe;
            a.RecommendedReason = "File nặng chủ yếu do Ghost cells / Phantom Objects / styles.xml — chế độ An toàn là đủ sạch và giữ nguyên 100% ảnh.";
        }
        else if (veryHeavyImages || manyShapes || a.EmbeddingCount > 0 || totalCtrls > 30)
        {
            a.RecommendedPreset = SmartPreset.MaxShrink;
            a.RecommendedReason = "File có ảnh rất nặng hoặc nhiều Shapes/OLE — khuyên dùng Siêu nhẹ (hoặc Cân bằng nếu cần ảnh nét cao).";
        }
        else
        {
            a.RecommendedPreset = SmartPreset.Balanced;
            a.RecommendedReason = "File có ảnh nặng kèm rác định dạng — chế độ Cân bằng giúp giảm mạnh dung lượng mà vẫn giữ độ nét.";
        }

        a.RecommendedOptions = CleanOptions.FromPreset(a.RecommendedPreset);
    }
}
