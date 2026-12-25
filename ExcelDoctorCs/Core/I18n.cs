using System;
using System.IO;
using System.Linq;
using System.Text;
using Microsoft.Win32;

namespace ExcelDoctor.Core;

public enum LangId
{
    VI = 0,
    EN = 1,
    ZH = 2,
    JA = 3,
    KO = 4,
    FR = 5,
    DE = 6,
    ES = 7
}

public sealed record LangStrings(
    string WinTitle,
    string HdrTitle,
    string HdrSub,
    string Footer,
    string TabSingle,
    string TabBatch,
    string TabTools,
    string BtnPickFile,
    string BtnAutoRec,
    string PlaceholderNoFile,
    string KpiSize,
    string KpiImages,
    string KpiObjects,
    string KpiBloat,
    string BreakdownTitle,
    string BreakdownEmpty,
    string CatMedia,
    string CatWorksheets,
    string CatDrawings,
    string CatEmbeddings,
    string CatStyles,
    string CatSharedStrings,
    string CatPivot,
    string CatPrinter,
    string CatCustomXml,
    string CatComments,
    string CatOther,
    string SubDiag,
    string SubSheets,
    string SubLog,
    string DiagEmpty,
    string LogEmpty,
    string SheetsTip,
    string RightTitle,
    string PresetSafe,
    string PresetBal,
    string PresetMax,
    string PresetData,
    string HintSafe,
    string HintBal,
    string HintMax,
    string HintData,
    string HintCustom,
    string Sec1Images,
    string ChkCompressImg,
    string LblMaxDim,
    string LblQualityPrefix,
    string DimKeepOrig,
    string ChkConvertPng,
    string Sec2Objects,
    string ChkRmPhantom,
    string ChkRmShapes,
    string ChkRmDrawings,
    string ChkRmControls,
    string ChkRmOle,
    string Sec3Bloat,
    string ChkTrimCells,
    string ChkCleanStyles,
    string ChkCleanStrings,
    string Sec4Junk,
    string ChkCleanNames,
    string ChkCleanPrinter,
    string ChkCleanCalc,
    string ChkCleanCxml,
    string ChkRmComments,
    string StatusReady,
    string BtnRunSingle,
    string BtnOpenFile,
    string BtnOpenFolder,
    string BtnBatchFiles,
    string BtnBatchFolder,
    string BtnBatchClear,
    string BtnBatchRun,
    string BatchPresetLbl,
    string BatchEmpty,
    string ToolsPickHint,
    string ToolsReadyPrefix,
    string ToolsReadySuffix,
    string ToolsLogHdr,
    string BtnToolOpenOut,
    string ToolsGuide,
    string[] ToolTitles,
    string[] ToolDescs,
    string[] ToolBtns
);

public static class I18n
{
    public static readonly string[] DisplayNames =
    {
        "Tiếng Việt",
        "English",
        "中文 (简体)",
        "日本語",
        "한국어",
        "Français",
        "Deutsch",
        "Español"
    };

    public static LangId LoadSaved()
    {
        try
        {
            using var key = Registry.CurrentUser.OpenSubKey(@"Software\ExcelDoctor");
            if (key?.GetValue("Language") is int v && v >= 0 && v < DisplayNames.Length)
                return (LangId)v;
        }
        catch { }
        return LangId.VI;
    }

    public static void Save(LangId id)
    {
        try
        {
            using var key = Registry.CurrentUser.CreateSubKey(@"Software\ExcelDoctor");
            key?.SetValue("Language", (int)id, RegistryValueKind.DWord);
        }
        catch { }
    }

    public static LangStrings Get(LangId id) => id switch
    {
        LangId.EN => En,
        LangId.ZH => Zh,
        LangId.JA => Ja,
        LangId.KO => Ko,
        LangId.FR => Fr,
        LangId.DE => De,
        LangId.ES => Es,
        _ => Vi
    };

    public static string BuildDiagnosticsReport(LangId lang, FileAnalysis a)
    {
        long totalImgBytes = a.Images.Sum(i => i.SizeBytes);
        int totalPhantoms = a.Sheets.Sum(s => s.PhantomShapes);
        int totalShapes = a.Sheets.Sum(s => s.TotalShapes);
        int totalExcess = a.Sheets.Sum(s => s.EmptyStyledCellsOutside);
        int hiddenSheets = a.Sheets.Count(s => !string.IsNullOrEmpty(s.HiddenState));
        bool heavyImages = a.Images.Count > 0 && (totalImgBytes > 300 * 1024 || a.Images.Any(i => i.SizeBytes > 200 * 1024));
        long embBytes = a.CategorySizes.GetValueOrDefault("embeddings");
        long styleBytes = a.CategorySizes.GetValueOrDefault("styles");
        string fn = Path.GetFileName(a.FilePath);

        var sb = new StringBuilder();
        if (lang == LangId.VI)
        {
            sb.AppendLine($"TÊN FILE: {fn}");
            sb.AppendLine($"Dung lượng: {OoxmlUtils.FormatSize(a.FileSizeBytes)}  |  Giải nén: {OoxmlUtils.FormatSize(a.UncompressedSizeBytes)}  |  Số mục ZIP: {a.EntryCount}");
            sb.AppendLine($"Số trang tính: {a.Sheets.Count}  |  Defined Names: {a.TotalDefinedNames} (lỗi #REF!: {a.BrokenDefinedNames})  |  SharedStrings: {a.SharedStringsCount:N0}");
            sb.AppendLine();
            sb.AppendLine("--- CHẨN ĐOÁN & ĐỀ XUẤT ---");
            int idx = 0;
            if (heavyImages)
                sb.AppendLine($"{++idx}. Hình ảnh (xl/media) nặng: {a.Images.Count} ảnh, tổng {OoxmlUtils.FormatSize(totalImgBytes)}. Nên bật Nén hình ảnh.");
            if (totalPhantoms > 0)
                sb.AppendLine($"{++idx}. Phát hiện {totalPhantoms:N0} đối tượng ẩn / kích thước 0x0 (Phantom Objects). Nên xóa.");
            if (totalShapes - totalPhantoms >= 30)
                sb.AppendLine($"{++idx}. Phát hiện {totalShapes - totalPhantoms:N0} Shapes / Objects. Cân nhắc xóa nếu không cần.");
            if (totalExcess > 0)
                sb.AppendLine($"{++idx}. Phát hiện {totalExcess:N0} ô trống định dạng thừa (Ghost cells) ngoài vùng dữ liệu. Nên cắt gọn.");
            if (a.TotalStylesXf > 300 || styleBytes > 100 * 1024)
                sb.AppendLine($"{++idx}. styles.xml chứa {a.TotalStylesXf:N0} cellXfs ({a.TotalCellStyles:N0} cellStyles). Nên gộp & dọn Styles rác.");
            if (a.BrokenDefinedNames > 0)
                sb.AppendLine($"{++idx}. Phát hiện {a.BrokenDefinedNames:N0} Defined Names lỗi (#REF!). Nên xóa.");
            if (a.EmbeddingCount > 0)
                sb.AppendLine($"{++idx}. Phát hiện {a.EmbeddingCount} file nhúng OLE Embeddings chiếm {OoxmlUtils.FormatSize(embBytes)}.");
            if (hiddenSheets > 0)
                sb.AppendLine($"{++idx}. Có {hiddenSheets} trang tính đang bị ẩn (hidden / veryHidden). Có thể xem ở tab Chi tiết từng Sheet hoặc hiện lại ở tab Tiện ích Excel.");
            if (a.PrinterSettingsCount > 0)
                sb.AppendLine($"{++idx}. Có {a.PrinterSettingsCount} file cấu hình máy in thừa (printerSettings). Nên dọn dẹp.");
            if (idx == 0)
                sb.AppendLine("1. File khá gọn gàng! Vẫn có thể nén tối ưu lại và làm mới calcChain.xml.");

            sb.AppendLine();
            sb.AppendLine(a.RecommendedPreset switch
            {
                SmartPreset.Safe => "► File nặng chủ yếu do Ghost cells / Phantom Objects / styles.xml — chế độ An toàn là đủ sạch và giữ nguyên 100% hình ảnh.",
                SmartPreset.MaxShrink => "► File có ảnh rất nặng hoặc nhiều Shapes/OLE — khuyên dùng Siêu nhẹ (hoặc Cân bằng nếu cần ảnh nét cao).",
                _ => "► File có ảnh nặng kèm rác định dạng — chế độ Cân bằng giúp giảm mạnh dung lượng mà vẫn giữ độ nét."
            });

            if (a.Images.Count > 0)
            {
                sb.AppendLine();
                sb.AppendLine("--- HÌNH ẢNH NẶNG NHẤT TRONG FILE (xl/media) ---");
                foreach (var img in a.Images.Take(8))
                {
                    string dim = img.Width > 0 ? $"{img.Width}x{img.Height}" : "?";
                    sb.AppendLine($"• {img.Filename}: {OoxmlUtils.FormatSize(img.SizeBytes)} ({dim})");
                }
            }
            return sb.ToString();
        }

        // English & international technical diagnostics
        sb.AppendLine($"FILE: {fn}");
        sb.AppendLine($"Size: {OoxmlUtils.FormatSize(a.FileSizeBytes)}  |  Uncompressed: {OoxmlUtils.FormatSize(a.UncompressedSizeBytes)}  |  Entries: {a.EntryCount}");
        sb.AppendLine($"Sheets: {a.Sheets.Count}  |  Defined Names: {a.TotalDefinedNames} (#REF!: {a.BrokenDefinedNames})  |  SharedStrings: {a.SharedStringsCount:N0}");
        sb.AppendLine();
        sb.AppendLine("--- DIAGNOSTICS & RECOMMENDATIONS ---");
        int n = 0;
        if (heavyImages)
            sb.AppendLine($"{++n}. Heavy media (xl/media): {a.Images.Count} images totaling {OoxmlUtils.FormatSize(totalImgBytes)}. Enable image compression.");
        if (totalPhantoms > 0)
            sb.AppendLine($"{++n}. Detected {totalPhantoms:N0} Phantom Objects (hidden or 0x0 size). Safe to remove.");
        if (totalShapes - totalPhantoms >= 30)
            sb.AppendLine($"{++n}. Detected {totalShapes - totalPhantoms:N0} Shapes / Objects. Consider removing if unused.");
        if (totalExcess > 0)
            sb.AppendLine($"{++n}. Detected {totalExcess:N0} Ghost cells (empty styled cells outside data range). Trim excess range.");
        if (a.TotalStylesXf > 300 || styleBytes > 100 * 1024)
            sb.AppendLine($"{++n}. styles.xml has {a.TotalStylesXf:N0} cellXfs ({a.TotalCellStyles:N0} cellStyles). Deduplicate & prune unused Styles.");
        if (a.BrokenDefinedNames > 0)
            sb.AppendLine($"{++n}. Detected {a.BrokenDefinedNames:N0} broken Defined Names (#REF!). Safe to delete.");
        if (a.EmbeddingCount > 0)
            sb.AppendLine($"{++n}. Detected {a.EmbeddingCount} OLE Embeddings using {OoxmlUtils.FormatSize(embBytes)}.");
        if (hiddenSheets > 0)
            sb.AppendLine($"{++n}. {hiddenSheets} hidden/veryHidden worksheets found (can be unhidden in Excel Utilities tab).");
        if (a.PrinterSettingsCount > 0)
            sb.AppendLine($"{++n}. Found {a.PrinterSettingsCount} redundant printerSettings parts. Safe to clean.");
        if (n == 0)
            sb.AppendLine("1. Workbook is clean! You can still re-pack and reset calcChain.xml.");

        sb.AppendLine();
        sb.AppendLine(a.RecommendedPreset switch
        {
            SmartPreset.Safe => "► Safe preset recommended — cleans formatting bloat while preserving 100% of images.",
            SmartPreset.MaxShrink => "► Heavy media or many Shapes/OLE detected — Max Shrink preset recommended (or Balanced for higher image quality).",
            _ => "► Balanced preset recommended — reduces file size significantly while keeping crisp image quality."
        });

        if (a.Images.Count > 0)
        {
            sb.AppendLine();
            sb.AppendLine("--- TOP HEAVY IMAGES (xl/media) ---");
            foreach (var img in a.Images.Take(8))
            {
                string dim = img.Width > 0 ? $"{img.Width}x{img.Height}" : "?";
                sb.AppendLine($"• {img.Filename}: {OoxmlUtils.FormatSize(img.SizeBytes)} ({dim})");
            }
        }
        return sb.ToString();
    }

    private static readonly LangStrings Vi = new(
        "Excel Doctor v4.0 — Sửa lỗi & Tiện ích File Excel (© hophuonglam@outlook.com)",
        "Excel Doctor — Sửa lỗi & Tiện ích File Excel toàn diện",
        "Kéo thả file .xlsx / .xlsm vào cửa sổ • Hỗ trợ Windows 7 / 8 / 10 / 11 • An toàn, không ghi đè file gốc",
        "© Bản quyền thuộc về: hophuonglam@outlook.com   |   Excel Doctor v4.0 (Windows 7 / 8 / 10 / 11)",
        "Phân tích & Sửa file", "Xử lý hàng loạt", "Tiện ích Excel",
        "Chọn file Excel", "Áp dụng Đề xuất Thông minh",
        "Chưa chọn file nào — chọn file bên trái hoặc kéo thả file .xlsx / .xlsm vào cửa sổ...",
        "Dung lượng gốc", "Hình ảnh (xl/media)", "Shapes / Ẩn (0x0)", "Ô thừa / Styles (xf)",
        "Phân bổ dung lượng thành phần bên trong file (OOXML)",
        "Chọn hoặc kéo thả file Excel để xem phân tích chi tiết tỷ trọng các thành phần...",
        "Hình ảnh (xl/media)", "Dữ liệu Sheet (XML)", "Đối tượng / Shapes / VML", "File nhúng OLE",
        "Định dạng (styles.xml)", "Chuỗi văn bản (SharedStrings)", "Bảng tổng hợp (PivotCache)", "Cấu hình máy in (printerSettings)",
        "Dữ liệu ẩn (CustomXML)", "Ghi chú (Comments / Notes)", "Thành phần khác",
        "Chẩn đoán & Đề xuất", "Chi tiết từng Sheet", "Nhật ký xử lý",
        "Chọn hoặc kéo thả file Excel (.xlsx / .xlsm) để chẩn đoán tự động.\r\n\r\nPhân tích nguyên nhân gây nặng: hình ảnh (xl/media), đối tượng ẩn (Phantom Objects 0x0), ô thừa (Ghost cells), styles.xml, Defined Names (#REF!), file nhúng OLE...",
        "Chưa thực hiện tối ưu hóa file nào.",
        "Chọn các trang tính (Worksheet) cần xử lý (bỏ tick nếu muốn giữ nguyên):",
        "Đề xuất thông minh & Tùy chọn tối ưu hóa",
        "An toàn", "Cân bằng", "Siêu nhẹ", "Chỉ giữ bảng",
        "► An toàn: Chỉ xóa Phantom Objects (0x0), Ghost cells, Styles rác & #REF! — giữ nguyên 100% ảnh & Shapes.",
        "► Cân bằng: Nén ảnh 1600px (75% JPEG, giữ alpha PNG), dọn Ghost cells & Styles rác (Khuyên dùng).",
        "► Siêu nhẹ: Nén ảnh mạnh (1024px, 65%), xóa Shapes/Controls/OLE (giữ ảnh & Charts), dọn CustomXML.",
        "► Chỉ giữ bảng: Xóa toàn bộ Drawing/Media/Controls/OLE — giữ nguyên 100% dữ liệu & công thức.",
        "► Tùy chỉnh: Đang sử dụng cấu hình chi tiết bạn đã chọn bên dưới.",
        "1. Nén hình ảnh đính kèm (xl/media)", "Nén hình ảnh trong file Excel (giữ nét, giảm dung lượng)",
        "Kích thước tối đa (px):", "Chất lượng JPEG:", "0 (Giữ nguyên)",
        "Chuyển PNG/BMP/TIFF không trong suốt sang JPEG (bảo toàn Alpha PNG)",
        "2. Xóa Objects / Shapes / Controls / OLE",
        "Xóa đối tượng ẩn / kích thước 0x0 (Phantom Objects — rất an toàn)",
        "Xóa toàn bộ Shapes / TextBox / Line (giữ nguyên ảnh & Charts)",
        "Xóa TOÀN BỘ Drawing & Hình ảnh đính kèm (chỉ giữ dữ liệu)",
        "Xóa Form Controls & ActiveX Controls (giữ VML của Comments)",
        "Xóa file nhúng OLE Embeddings (PDF, Word, Excel nhúng...)",
        "3. Vùng định dạng thừa & Styles",
        "Cắt gọn dòng/cột trống định dạng thừa (Ghost cells & Dimension)",
        "Dọn dẹp & gộp Styles rác (styles.xml — lỗi quá nhiều cellXfs)",
        "Dọn dẹp chuỗi không sử dụng (xl/sharedStrings.xml)",
        "4. Dữ liệu rác hệ thống & Khác",
        "Xóa Defined Names lỗi (#REF!)", "Xóa cấu hình máy in thừa (printerSettings)",
        "Làm mới calcChain.xml", "Xóa dữ liệu ẩn CustomXML", "Xóa toàn bộ Ghi chú (Comments / Threaded Comments)",
        "Sẵn sàng — Chọn hoặc kéo thả file Excel (.xlsx / .xlsm) để bắt đầu.",
        "Bắt đầu Sửa lỗi & Tối ưu", "Mở file", "Mở thư mục",
        "Thêm nhiều file", "Thêm cả thư mục", "Xóa danh sách", "Chạy tối ưu tất cả",
        "Mức tối ưu áp dụng cho cả danh sách:",
        "Chưa có file nào trong danh sách.\r\nBấm 'Thêm nhiều file', 'Thêm cả thư mục' hoặc kéo thả nhiều file Excel vào cửa sổ!",
        "Bước 1: Bấm 'Chọn file Excel' bên trái (hoặc kéo thả file vào đây) — rồi bấm trực tiếp tiện ích bên dưới.",
        "Đang chọn: ", "   —   Bấm trực tiếp các tiện ích bên dưới để chạy ngay!",
        "Kết quả & Nhật ký thực hiện (An toàn — không ghi đè file gốc)", "Mở kết quả / Thư mục",
        "Hướng dẫn:\r\n  Bước 1: Bấm 'Chọn file Excel' ở trên cùng (dùng chung với Tab 1) hoặc kéo thả file.\r\n  Bước 2: Bấm trực tiếp 1 trong 6 tiện ích phía trên để xuất kết quả an toàn!",
        new[] { "1. Tách từng Sheet thành file riêng", "2. Trích xuất Ảnh & File nhúng OLE", "3. Hiện toàn bộ Sheet ẩn (Unhide All)", "4. Chuyển Công thức → Giá trị (Values)", "5. Xóa toàn bộ Siêu liên kết (Hyperlinks)", "6. Gộp nhiều file Excel thành 1 file" },
        new[] {
            "Tách mỗi trang tính (Worksheet) thành 1 file .xlsx độc lập, giữ nguyên 100% styles, hình ảnh, Charts & công thức.",
            "Trích xuất toàn bộ hình ảnh (xl/media) và file nhúng OLE (xl/embeddings) ra thư mục riêng.",
            "Gỡ bỏ trạng thái ẩn (hidden) và ẩn sâu (veryHidden) cho toàn bộ trang tính trong xl/workbook.xml.",
            "Xóa thẻ công thức (<f>) và externalLinks, giữ nguyên giá trị tính toán (<v>) để mở file tức thì.",
            "Xóa toàn bộ thẻ <hyperlinks> và liên kết .rels thừa trên mọi trang tính, giữ nguyên 100% nội dung chữ.",
            "Gộp toàn bộ trang tính từ file đang chọn cùng các file Excel khác vào 1 file duy nhất (hợp nhất sharedStrings & ngày tháng)."
        },
        new[] { "Tách thành từng file", "Trích xuất ra thư mục", "Hiện tất cả Sheet ẩn", "Chuyển sang Giá trị", "Xóa toàn bộ Hyperlinks", "Chọn thêm file để gộp" }
    );

    private static readonly LangStrings En = new(
        "Excel Doctor v4.0 — Excel Repair & Optimization Suite (© hophuonglam@outlook.com)",
        "Excel Doctor — Excel Bloat Fixer & OOXML Toolkit",
        "Drag & drop .xlsx / .xlsm files here • Windows 7 / 8 / 10 / 11 • Safe non-destructive output",
        "© Copyright: hophuonglam@outlook.com   |   Excel Doctor v4.0 (Windows 7 / 8 / 10 / 11)",
        "Analyze & Fix", "Batch Mode", "Excel Utilities",
        "Select Excel File", "Apply Smart Recommendation",
        "No file selected — click 'Select Excel File' or drag & drop a .xlsx / .xlsm file here...",
        "Original Size", "Media (xl/media)", "Shapes / 0x0", "Ghost Cells / XFs",
        "Internal OOXML Component Size Breakdown",
        "Select or drop an Excel workbook to inspect internal component bloat...",
        "Images (xl/media)", "Worksheets (XML)", "Objects / Shapes / VML", "OLE Embeddings",
        "Styles (styles.xml)", "SharedStrings (XML)", "PivotCache / Tables", "printerSettings",
        "Hidden CustomXML", "Comments / Notes", "Other Parts",
        "Diagnostics & Advice", "Sheet Details", "Execution Log",
        "Select or drag & drop an Excel file (.xlsx / .xlsm) to run automatic OOXML diagnostics.\r\n\r\nDetects heavy media, phantom 0x0 shapes, ghost formatted rows/columns, bloated styles.xml, broken #REF! Defined Names, and more.",
        "No optimization run yet.",
        "Select Worksheets to process (uncheck to skip a sheet):",
        "Smart Presets & Optimization Options",
        "Safe", "Balanced", "Max Shrink", "Data Only",
        "► Safe: Removes phantom 0x0 objects, ghost cells, unused styles & #REF! names — keeps 100% images & shapes.",
        "► Balanced: Compresses images (1600px, 75% JPEG, alpha PNG), trims ghost cells & styles (Recommended).",
        "► Max Shrink: Strong compression (1024px, 65%), removes Shapes/Controls/OLE (keeps images & Charts).",
        "► Data Only: Strips all Drawings/Media/Controls/OLE — preserves 100% cell values, tables & formulas.",
        "► Custom: Using your customized option checkboxes below.",
        "1. Embedded Image Compression (xl/media)", "Compress embedded images (preserve visual clarity)",
        "Max dimension (px):", "JPEG Quality:", "0 (Original)",
        "Convert opaque PNG/BMP/TIFF to JPEG (preserve transparent PNG alpha)",
        "2. Objects / Shapes / Controls / OLE",
        "Remove hidden / 0x0 phantom objects (completely safe)",
        "Remove all Shapes / TextBoxes / Lines (keep images & Charts)",
        "Remove ALL Drawings & embedded images (data only)",
        "Remove Form Controls & ActiveX Controls (keep Comment VML)",
        "Remove OLE Embedded Objects (embedded PDF, Word, Excel...)",
        "3. Excess Formatting & Styles",
        "Trim excess formatted blank rows/columns (Ghost cells & Dimension)",
        "Deduplicate & prune unused styles (styles.xml cellXfs)",
        "Prune unreferenced strings (xl/sharedStrings.xml)",
        "4. System Junk & Other",
        "Remove broken Defined Names (#REF!)", "Remove printerSettings blobs",
        "Reset calcChain.xml", "Remove hidden CustomXML", "Remove all Comments / Threaded Comments",
        "Ready — Select or drag & drop an Excel file (.xlsx / .xlsm) to begin.",
        "Start Repair & Optimize", "Open File", "Open Folder",
        "Add Multiple Files", "Add Folder", "Clear List", "Optimize All Files",
        "Preset applied to all batch files:",
        "No files queued for batch optimization.\r\nClick 'Add Multiple Files', 'Add Folder', or drag & drop files here!",
        "Step 1: Click 'Select Excel File' on the left (or drag & drop here) — then click any utility below.",
        "Selected: ", "   —   Click any utility button below to execute immediately!",
        "Utility Output & Log (Safe — original files are never overwritten)", "Open Output / Folder",
        "Quick Guide:\r\n  Step 1: Click 'Select Excel File' at the top bar (shared with Tab 1) or drag & drop a file.\r\n  Step 2: Click any of the 6 utilities above to generate the output file/folder safely!",
        new[] { "1. Split Workbook by Sheets", "2. Extract Media & OLE Files", "3. Unhide All Sheets", "4. Convert Formulas → Values", "5. Remove All Hyperlinks", "6. Merge Multiple Workbooks" },
        new[] {
            "Splits every Worksheet into its own standalone .xlsx file, preserving 100% styles, images, charts & formulas.",
            "Extracts all embedded images (xl/media) and OLE documents (xl/embeddings) into a clean folder.",
            "Unhides every hidden and veryHidden Worksheet in xl/workbook.xml in one click.",
            "Strips formula tags (<f>) and externalLinks while preserving cached values (<v>) for instant opening.",
            "Removes all <hyperlinks> and external link relationships across all sheets while keeping cell text intact.",
            "Merges all Worksheets from the selected workbook and additional files into one unified .xlsx workbook."
        },
        new[] { "Split into Files", "Extract to Folder", "Unhide All Sheets", "Convert to Values", "Remove Hyperlinks", "Select Files to Merge" }
    );

    private static readonly LangStrings Zh = new(
        "Excel Doctor v4.0 — Excel 瘦身修复与工具箱 (© hophuonglam@outlook.com)",
        "Excel Doctor — Excel 体积优化与 OOXML 工具箱",
        "拖放 .xlsx / .xlsm 文件至此 • Windows 7 / 8 / 10 / 11 • 安全不覆盖原文件",
        "© 版权所有: hophuonglam@outlook.com   |   Excel Doctor v4.0 (Windows 7 / 8 / 10 / 11)",
        "分析与优化", "批量处理", "Excel 工具",
        "选择 Excel 文件", "应用智能推荐",
        "尚未选择文件 — 请点击左侧按钮或拖放 .xlsx / .xlsm 文件至此...",
        "原始大小", "图片 (xl/media)", "形状 / 隐藏 (0x0)", "冗余单元格 / XF",
        "内部 OOXML 组件体积占比",
        "选择或拖放 Excel 文件以查看内部组件占比...",
        "图片 (xl/media)", "工作表数据 (XML)", "图形 / Shapes / VML", "OLE 嵌入文件",
        "样式 (styles.xml)", "共享字符串 (SharedStrings)", "数据透视缓存 (PivotCache)", "打印设置 (printerSettings)",
        "隐藏 CustomXML", "批注 (Comments)", "其他组件",
        "诊断与建议", "工作表详情", "处理日志",
        "选择或拖放 Excel 文件 (.xlsx / .xlsm) 进行自动诊断。\r\n\r\n自动检测大图、隐藏 0x0 图形、冗余空白格、膨胀 styles.xml、无效 #REF! 名称等。",
        "尚未执行优化。",
        "勾选要处理的工作表（取消勾选则跳过）：",
        "智能预设与优化选项",
        "安全模式", "均衡推荐", "极限瘦身", "仅留数据",
        "► 安全：仅清理 0x0 隐藏对象、冗余空白格、无效样式与 #REF! — 100% 保留图片和图形。",
        "► 均衡：压缩图片 (1600px, 75% JPEG, 保留透明 PNG)，清理冗余格式与样式（推荐）。",
        "► 极限瘦身：强力压缩 (1024px, 65%)，删除 Shapes/Controls/OLE（保留图片与图表）。",
        "► 仅留数据：清除所有图形、图片、控件与 OLE — 100% 保留数据与公式。",
        "► 自定义：正在使用下方手动勾选的配置。",
        "1. 压缩嵌入图片 (xl/media)", "压缩工作簿中的图片（保持清晰，减小体积）",
        "最大尺寸 (px):", "JPEG 质量:", "0 (保持原尺寸)",
        "将不透明 PNG/BMP/TIFF 转为 JPEG（保留透明 PNG）",
        "2. 删除对象 / Shapes / 控件 / OLE",
        "删除隐藏 / 0x0 幽灵对象（非常安全）",
        "删除所有 Shapes / 文本框 / 线条（保留图片和图表）",
        "删除所有 Drawing 与嵌入图片（仅保留数据）",
        "删除表单控件与 ActiveX 控件（保留批注 VML）",
        "删除 OLE 嵌入对象（嵌入的 PDF、Word、Excel...）",
        "3. 冗余格式区域与样式",
        "裁剪多余空白格式行/列（Ghost cells & Dimension）",
        "合并并清理未使用的样式（styles.xml cellXfs）",
        "清理未引用的共享字符串（xl/sharedStrings.xml）",
        "4. 系统冗余数据与其他",
        "删除错误定义名称 (#REF!)", "删除冗余打印配置 (printerSettings)",
        "重置 calcChain.xml", "删除隐藏 CustomXML", "删除所有批注 (Comments)",
        "就绪 — 请选择或拖放 Excel 文件 (.xlsx / .xlsm) 开始。",
        "开始修复与优化", "打开文件", "打开文件夹",
        "添加多个文件", "添加文件夹", "清空列表", "全部开始优化",
        "应用于所有批量文件的预设:",
        "列表中暂无文件。\r\n请点击“添加多个文件”、“添加文件夹”或直接拖放多个文件！",
        "第 1 步：点击左侧“选择 Excel 文件”（或直接拖放）— 然后点击下方工具立即运行。",
        "已选择: ", "   —   点击下方任意工具即可立即执行！",
        "工具输出与日志（安全 — 永不覆盖原文件）", "打开结果 / 文件夹",
        "使用指南：\r\n  第 1 步：点击顶部“选择 Excel 文件”（与第 1 页同步）或拖放文件。\r\n  第 2 步：点击上方 6 个工具中的任意一个立即执行！",
        new[] { "1. 按工作表拆分文件", "2. 提取图片与 OLE 文件", "3. 取消隐藏全部工作表", "4. 公式转数值 (Values)", "5. 删除全部超链接 (Hyperlinks)", "6. 合并多个工作簿为 1 个" },
        new[] {
            "将每个工作表拆分为独立的 .xlsx 文件，100% 保留样式、图片、图表和公式。",
            "将所有嵌入图片 (xl/media) 和 OLE 嵌入文件 (xl/embeddings) 提取到文件夹。",
            "一键取消 xl/workbook.xml 中所有 hidden 和 veryHidden 工作表的隐藏状态。",
            "移除公式标签 (<f>) 与外部链接，保留计算结果 (<v>)，瞬间打开大文件。",
            "清除所有工作表的 <hyperlinks> 与外部链接，同时 100% 保留单元格文本。",
            "将当前文件与其他多个 Excel 文件的所有工作表合并为 1 个工作簿。"
        },
        new[] { "拆分为多个文件", "提取到文件夹", "取消全部隐藏", "转换为数值", "清除全部超链接", "选择文件合并" }
    );

    private static readonly LangStrings Ja = new(
        "Excel Doctor v4.0 — Excel 軽量化・修復ツール (© hophuonglam@outlook.com)",
        "Excel Doctor — Excel 肥大化修復 & OOXML ツールキット",
        ".xlsx / .xlsm をドラッグ＆ドロップ • Windows 7 / 8 / 10 / 11 • 元ファイルを上書きしません",
        "© 著作権: hophuonglam@outlook.com   |   Excel Doctor v4.0 (Windows 7 / 8 / 10 / 11)",
        "分析・最適化", "一括処理", "Excel ツール",
        "Excel ファイル選択", "スマート推奨を適用",
        "ファイル未選択 — 左のボタンから選択するかドラッグ＆ドロップしてください...",
        "元のサイズ", "画像 (xl/media)", "図形 / 非表示 (0x0)", "余分セル / XF",
        "OOXML 内部コンポーネント別の容量内訳",
        "Excel ファイルを選択またはドロップして容量内訳を確認...",
        "画像 (xl/media)", "ワークシート (XML)", "図形 / Shapes / VML", "OLE 埋め込み",
        "スタイル (styles.xml)", "共有文字列 (SharedStrings)", "ピボットキャッシュ (PivotCache)", "印刷設定 (printerSettings)",
        "非表示 CustomXML", "コメント (Comments)", "その他",
        "診断と提案", "シート詳細", "処理ログ",
        "Excel ファイル (.xlsx / .xlsm) を選択またはドロップすると自動診断を実行します。\r\n\r\n重い画像、0x0 幽霊図形、余分な書式セル、肥大化した styles.xml、#REF! 名前定義などを検出します。",
        "まだ最適化を実行していません。",
        "処理対象のシートを選択（チェックを外すとスキップ）:",
        "スマートプリセット & 最適化オプション",
        "安全", "バランス", "最大圧縮", "データのみ",
        "► 安全：0x0 非表示オブジェクト・余分セル・不要スタイル・#REF! のみ削除（画像・図形を100%保持）。",
        "► バランス：画像を 1600px (JPEG 75%, 透過PNG保持) に圧縮し、余分セルとスタイルを整理（推奨）。",
        "► 最大圧縮：強圧縮 (1024px, 65%)、図形/コントロール/OLEを削除（画像とグラフは保持）。",
        "► データのみ：すべての図形・画像・コントロール・OLEを削除し、値と数式のみ保持。",
        "► カスタム：手動で設定したオプションを使用中。",
        "1. 埋め込み画像の圧縮 (xl/media)", "埋め込み画像を圧縮（鮮明さを保ち軽量化）",
        "最大サイズ (px):", "JPEG 品質:", "0 (元のまま)",
        "不透明な PNG/BMP/TIFF を JPEG に変換（透過 PNG は維持）",
        "2. オブジェクト / 図形 / コントロール / OLE の削除",
        "非表示 / 0x0 幽霊オブジェクトを削除（安全）",
        "すべての図形・テキストボックスを削除（画像・グラフは保持）",
        "すべての Drawing と画像を削除（データのみ保持）",
        "フォームコントロール / ActiveX を削除（コメントVMLは保持）",
        "OLE 埋め込みオブジェクトを削除（埋め込み PDF/Word/Excel 等）",
        "3. 余分な書式範囲 & スタイル",
        "余分な空白書式行・列をトリム（Ghost cells & Dimension）",
        "未使用スタイルの統合・削除（styles.xml cellXfs）",
        "未使用の共有文字列を削除（xl/sharedStrings.xml）",
        "4. システム不要データ・その他",
        "エラー名前定義 (#REF!) を削除", "不要な印刷設定 (printerSettings) を削除",
        "calcChain.xml をリセット", "非表示 CustomXML を削除", "すべてのコメント (Comments) を削除",
        "準備完了 — Excel ファイル (.xlsx / .xlsm) を選択またはドロップしてください。",
        "修復・最適化を開始", "ファイルを開く", "フォルダを開く",
        "複数ファイル追加", "フォルダ追加", "クリア", "すべて最適化",
        "一括処理に適用するプリセット:",
        "処理待ちファイルがありません。\r\n「複数ファイル追加」「フォルダ追加」またはドラッグ＆ドロップしてください！",
        "手順 1：左の「Excel ファイル選択」を押す（またはドロップ）→ 下のツールをすぐ実行できます。",
        "選択中: ", "   —   下のツールボタンを押すとすぐ実行されます！",
        "実行結果 & ログ（安全 — 元ファイルは上書きされません）", "結果・フォルダを開く",
        "使い方：\r\n  手順 1：上部の「Excel ファイル選択」（タブ1と共通）を押すかドロップ。\r\n  手順 2：上の 6 つのツールから実行したい機能をクリック！",
        new[] { "1. シートごとに分割", "2. 画像 & OLE 抽出", "3. 非表示シート全表示", "4. 数式 → 値に変換", "5. 全ハイパーリンク削除", "6. 複数ブックを結合" },
        new[] {
            "各シートを独立した .xlsx ファイルに分割（書式・画像・グラフ・数式を100%保持）。",
            "埋め込み画像 (xl/media) と OLE ファイル (xl/embeddings) をすべてフォルダに抽出。",
            "xl/workbook.xml 内のすべての hidden / veryHidden シートを一括で再表示。",
            "数式 (<f>) と外部リンクを除去し、計算結果 (<v>) のみ残して高速化。",
            "セルの文字を保ったまま全シートの <hyperlinks> と外部リンクを一括削除。",
            "選択中のファイルと他の Excel ファイルの全シートを 1 つのブックに結合。"
        },
        new[] { "シート分割を実行", "フォルダへ抽出", "全シート再表示", "値に変換する", "リンク全削除", "ファイルを選んで結合" }
    );

    private static readonly LangStrings Ko = new(
        "Excel Doctor v4.0 — Excel 최적화 & 오류 복구 (© hophuonglam@outlook.com)",
        "Excel Doctor — Excel 용량 최적화 & OOXML 도구 모음",
        ".xlsx / .xlsm 파일 드래그 앤 드롭 • Windows 7 / 8 / 10 / 11 • 원본 파일 안전 보호",
        "© 저작권: hophuonglam@outlook.com   |   Excel Doctor v4.0 (Windows 7 / 8 / 10 / 11)",
        "분석 및 최적화", "일괄 처리", "Excel 유틸리티",
        "Excel 파일 선택", "스마트 추천 적용",
        "선택된 파일 없음 — 왼쪽 버튼을 누르거나 .xlsx / .xlsm 파일을 끌어다 놓으세요...",
        "원본 크기", "이미지 (xl/media)", "도형 / 숨김 (0x0)", "빈 셀 / XF",
        "내부 OOXML 구성 요소별 용량 분석",
        "Excel 파일을 선택하거나 끌어다 놓으면 내부 용량 구성을 분석합니다...",
        "이미지 (xl/media)", "워크시트 (XML)", "도형 / Shapes / VML", "OLE 임베디드 파일",
        "스타일 (styles.xml)", "공유 문자열 (SharedStrings)", "피벗 캐시 (PivotCache)", "인쇄 설정 (printerSettings)",
        "숨겨진 CustomXML", "메모 / 주석 (Comments)", "기타 항목",
        "진단 및 권장", "시트별 상세", "작업 로그",
        "Excel 파일(.xlsx / .xlsm)을 선택하거나 끌어다 놓으면 자동으로 진단합니다.\r\n\r\n대용량 이미지, 0x0 숨겨진 개체, 빈 서식 셀, 비대해진 styles.xml, 깨진 #REF! 이름 정의 등을 탐지합니다.",
        "아직 최적화를 실행하지 않았습니다.",
        "처리할 시트를 선택하세요 (체크 해제 시 해당 시트 유지):",
        "스마트 프리셋 및 최적화 옵션",
        "안전", "균형", "최대 압축", "데이터만",
        "► 안전: 0x0 숨겨진 개체, 빈 서식 셀, 미사용 스타일 및 #REF!만 제거 (이미지/도형 100% 보존).",
        "► 균형: 이미지 1600px (JPEG 75%, 투명 PNG 유지) 압축 + 빈 셀 및 스타일 정리 (권장).",
        "► 최대 압축: 강력 압축 (1024px, 65%), 도형/컨트롤/OLE 제거 (이미지 및 차트 유지).",
        "► 데이터만: 모든 Drawing/이미지/컨트롤/OLE 제거 — 셀 값과 수식만 100% 유지.",
        "► 사용자 지정: 아래에서 직접 선택한 옵션을 적용 중입니다.",
        "1. 내장 이미지 압축 (xl/media)", "내장 이미지 압축 (선명도 유지, 용량 절감)",
        "최대 크기 (px):", "JPEG 품질:", "0 (원본 유지)",
        "불투명 PNG/BMP/TIFF를 JPEG로 변환 (투명 PNG 유지)",
        "2. 개체 / 도형 / 컨트롤 / OLE 제거",
        "숨겨진 / 0x0 유령 개체 제거 (매우 안전)",
        "모든 도형 / 텍스트 상자 / 선 제거 (이미지 및 차트 유지)",
        "모든 Drawing 및 내장 이미지 제거 (데이터만 유지)",
        "양식 컨트롤 및 ActiveX 컨트롤 제거 (메모 VML 유지)",
        "OLE 임베디드 개체 제거 (내장 PDF, Word, Excel 등)",
        "3. 불필요한 서식 범위 및 스타일",
        "불필요한 빈 서식 행/열 정리 (Ghost cells & Dimension)",
        "미사용 스타일 중복 제거 및 정리 (styles.xml cellXfs)",
        "미사용 공유 문자열 정리 (xl/sharedStrings.xml)",
        "4. 시스템 불필요 데이터 및 기타",
        "깨진 이름 정의 (#REF!) 제거", "불필요한 인쇄 설정 (printerSettings) 제거",
        "calcChain.xml 초기화", "숨겨진 CustomXML 제거", "모든 메모 / 스레드 댓글 (Comments) 제거",
        "준비 완료 — Excel 파일(.xlsx / .xlsm)을 선택하거나 끌어다 놓으세요.",
        "수정 및 최적화 시작", "파일 열기", "폴더 열기",
        "여러 파일 추가", "폴더 추가", "목록 지우기", "전체 최적화 실행",
        "일괄 처리에 적용할 프리셋:",
        "대기 중인 파일이 없습니다.\r\n'여러 파일 추가', '폴더 추가'를 누르거나 파일을 끌어다 놓으세요!",
        "1단계: 왼쪽 'Excel 파일 선택'을 누르거나 끌어다 놓은 뒤 아래 도구를 바로 실행하세요.",
        "선택됨: ", "   —   아래 유틸리티 버튼을 눌러 바로 실행하세요!",
        "유틸리티 결과 및 로그 (안전 — 원본 파일은 덮어쓰지 않음)", "결과 / 폴더 열기",
        "사용 방법:\r\n  1단계: 상단 'Excel 파일 선택'(탭 1과 공유) 클릭 또는 드래그 앤 드롭.\r\n  2단계: 위 6가지 유틸리티 중 원하는 기능을 클릭해 바로 실행하세요!",
        new[] { "1. 시트별 파일 분할", "2. 이미지 및 OLE 추출", "3. 숨겨진 시트 표시", "4. 수식 → 값 변환", "5. 하이퍼링크 제거", "6. 여러 통합 문서 병합" },
        new[] {
            "각 시트를 독립된 .xlsx 파일로 분할하며 서식, 이미지, 차트, 수식을 100% 유지합니다.",
            "내장된 모든 이미지(xl/media)와 OLE 파일(xl/embeddings)을 폴더로 추출합니다.",
            "xl/workbook.xml의 모든 hidden 및 veryHidden 시트를 한 번에 다시 표시합니다.",
            "수식 태그(<f>)와 외부 링크를 제거하고 계산된 값(<v>)만 남겨 즉시 열리도록 합니다.",
            "셀 텍스트를 100% 유지하면서 모든 시트의 <hyperlinks>와 외부 링크를 제거합니다.",
            "선택한 파일과 추가 Excel 파일의 모든 시트를 하나의 통합 문서로 병합합니다."
        },
        new[] { "시트 분할 실행", "폴더로 추출", "숨김 시트 표시", "값으로 변환", "하이퍼링크 삭제", "병합할 파일 선택" }
    );

    private static readonly LangStrings Fr = new(
        "Excel Doctor v4.0 — Optimisation & Outils Excel (© hophuonglam@outlook.com)",
        "Excel Doctor — Réparation & Boîte à outils OOXML Excel",
        "Glissez-déposez .xlsx / .xlsm • Windows 7 / 8 / 10 / 11 • Fichier original préservé",
        "© Copyright: hophuonglam@outlook.com   |   Excel Doctor v4.0 (Windows 7 / 8 / 10 / 11)",
        "Analyser & Réparer", "Traitement par lot", "Outils Excel",
        "Choisir un fichier", "Appliquer la recommandation",
        "Aucun fichier sélectionné — cliquez à gauche ou glissez-déposez un .xlsx / .xlsm...",
        "Taille initiale", "Images (xl/media)", "Formes / 0x0", "Cellules / XF",
        "Répartition des composants internes OOXML",
        "Sélectionnez ou déposez un classeur Excel pour analyser sa structure...",
        "Images (xl/media)", "Feuilles (XML)", "Formes / Shapes / VML", "Objets OLE",
        "Styles (styles.xml)", "Chaînes (SharedStrings)", "PivotCache / Tables", "Paramètres imprimante",
        "CustomXML caché", "Commentaires (Comments)", "Autres éléments",
        "Diagnostic & Conseils", "Détails feuilles", "Journal d'exécution",
        "Sélectionnez ou glissez-déposez un fichier Excel (.xlsx / .xlsm) pour lancer le diagnostic OOXML automatique.",
        "Aucune optimisation exécutée pour le moment.",
        "Sélectionnez les feuilles à traiter (décochez pour ignorer) :",
        "Préréglages intelligents & Options",
        "Sûr", "Équilibré", "Maxi léger", "Données",
        "► Sûr : Supprime objets 0x0, cellules fantômes, styles inutilisés & #REF! — conserve 100% des images.",
        "► Équilibré : Compresse les images (1600px, JPEG 75%, PNG alpha), nettoie cellules et styles (Recommandé).",
        "► Maxi léger : Forte compression (1024px, 65%), supprime Shapes/Contrôles/OLE (garde images & graphiques).",
        "► Données : Supprime tous Drawings/Médias/Contrôles/OLE — garde 100% des données & formules.",
        "► Personnalisé : Utilise vos options cochées ci-dessous.",
        "1. Compression d'images (xl/media)", "Compresser les images intégrées (qualité nette, poids réduit)",
        "Dimension max (px) :", "Qualité JPEG :", "0 (Originale)",
        "Convertir PNG/BMP/TIFF opaques en JPEG (préserve PNG transparent)",
        "2. Supprimer Objets / Shapes / Contrôles / OLE",
        "Supprimer objets cachés / 0x0 (très sûr)",
        "Supprimer toutes les formes / zones de texte (garde images & graphiques)",
        "Supprimer TOUS les Drawings et images intégrées (données seules)",
        "Supprimer contrôles de formulaire & ActiveX (garde VML commentaires)",
        "Supprimer objets OLE intégrés (PDF, Word, Excel...)",
        "3. Plages vides formatées & Styles",
        "Rogner lignes/colonnes vides formatées (Ghost cells & Dimension)",
        "Dédupliquer et nettoyer styles inutilisés (styles.xml cellXfs)",
        "Nettoyer chaînes non utilisées (xl/sharedStrings.xml)",
        "4. Données système & Autres",
        "Supprimer noms définis cassés (#REF!)", "Supprimer printerSettings superflus",
        "Réinitialiser calcChain.xml", "Supprimer CustomXML caché", "Supprimer tous les commentaires",
        "Prêt — Sélectionnez ou glissez-déposez un fichier Excel (.xlsx / .xlsm).",
        "Lancer l'optimisation", "Ouvrir", "Dossier",
        "Ajouter fichiers", "Ajouter dossier", "Vider", "Tout optimiser",
        "Préréglage appliqué au lot :",
        "Aucun fichier en attente.\r\nCliquez sur « Ajouter fichiers », « Ajouter dossier » ou glissez-déposez des fichiers !",
        "Étape 1 : Choisissez un fichier Excel à gauche — puis lancez un outil ci-dessous.",
        "Sélectionné : ", "   —   Cliquez sur un outil ci-dessous pour exécuter !",
        "Résultat & Journal (Sûr — le fichier original n'est jamais écrasé)", "Ouvrir le résultat",
        "Guide :\r\n  Étape 1 : Sélectionnez un fichier Excel en haut (partagé avec l'onglet 1).\r\n  Étape 2 : Cliquez sur l'un des 6 outils ci-dessus !",
        new[] { "1. Scinder par feuille", "2. Extraire Images & OLE", "3. Afficher les feuilles", "4. Formules → Valeurs", "5. Supprimer Hyperlinks", "6. Fusionner classeurs" },
        new[] {
            "Sépare chaque feuille en fichier .xlsx indépendant en conservant styles, images, graphiques et formules.",
            "Extrait toutes les images (xl/media) et fichiers OLE (xl/embeddings) dans un dossier.",
            "Affiche toutes les feuilles masquées (hidden et veryHidden) en un clic.",
            "Supprime les formules (<f>) et liens externes en conservant les valeurs (<v>).",
            "Supprime tous les liens hypertexte (<hyperlinks>) tout en gardant le texte des cellules.",
            "Fusionne les feuilles du classeur actif et d'autres fichiers Excel en un seul fichier."
        },
        new[] { "Scinder les feuilles", "Extraire vers dossier", "Afficher les feuilles", "Convertir en valeurs", "Supprimer les liens", "Fusionner des fichiers" }
    );

    private static readonly LangStrings De = new(
        "Excel Doctor v4.0 — Excel-Optimierung & Werkzeuge (© hophuonglam@outlook.com)",
        "Excel Doctor — Excel-Reparatur & OOXML-Toolkit",
        ".xlsx / .xlsm hierher ziehen • Windows 7 / 8 / 10 / 11 • Originaldatei bleibt unverändert",
        "© Copyright: hophuonglam@outlook.com   |   Excel Doctor v4.0 (Windows 7 / 8 / 10 / 11)",
        "Analysieren & Rep.", "Stapelverarbeitung", "Excel-Werkzeuge",
        "Excel-Datei wählen", "Empfehlung anwenden",
        "Keine Datei gewählt — klicken Sie links oder ziehen Sie eine .xlsx / .xlsm Datei hierher...",
        "Originalgröße", "Bilder (xl/media)", "Shapes / 0x0", "Leere Zellen / XF",
        "Größenverteilung der OOXML-Komponenten",
        "Excel-Datei wählen oder ablegen, um die interne Größenverteilung zu prüfen...",
        "Bilder (xl/media)", "Arbeitsblätter (XML)", "Objekte / Shapes / VML", "OLE-Einbettungen",
        "Formate (styles.xml)", "Texte (SharedStrings)", "PivotCache / Tabellen", "Druckereinstellungen",
        "Verstecktes CustomXML", "Kommentare (Comments)", "Sonstiges",
        "Diagnose & Tipps", "Blattdetails", "Protokoll",
        "Wählen oder ziehen Sie eine Excel-Datei (.xlsx / .xlsm) hierher für die automatische OOXML-Diagnose.",
        "Noch keine Optimierung durchgeführt.",
        "Zu verarbeitende Blätter auswählen (Abwählen zum Überspringen):",
        "Smart-Profile & Optimierungsoptionen",
        "Sicher", "Ausgewogen", "Max. klein", "Nur Daten",
        "► Sicher: Entfernt 0x0-Objekte, leere Formatzeilen, ungenutzte Stile & #REF! — behält 100% Bilder.",
        "► Ausgewogen: Komprimiert Bilder (1600px, 75% JPEG, Alpha-PNG), bereinigt Zellen & Stile (Empfohlen).",
        "► Max. klein: Starke Kompression (1024px, 65%), entfernt Shapes/Steuerelemente/OLE (behält Bilder & Charts).",
        "► Nur Daten: Entfernt alle Drawings/Medien/Steuerelemente/OLE — behält 100% Daten & Formeln.",
        "► Benutzerdefiniert: Verwendet Ihre manuell gewählten Optionen.",
        "1. Bildkomprimierung (xl/media)", "Eingebettete Bilder komprimieren (scharf & kompakt)",
        "Max. Größe (px):", "JPEG-Qualität:", "0 (Original)",
        "Undurchsichtige PNG/BMP/TIFF in JPEG umwandeln (behält PNG-Transparenz)",
        "2. Objekte / Shapes / Steuerelemente / OLE",
        "Versteckte / 0x0-Geisterobjekte entfernen (sehr sicher)",
        "Alle Shapes / Textfelder entfernen (behält Bilder & Diagramme)",
        "ALLE Drawings & eingebetteten Bilder entfernen (nur Daten)",
        "Formular- & ActiveX-Steuerelemente entfernen (behält Kommentar-VML)",
        "OLE-Einbettungen entfernen (PDF, Word, Excel...)",
        "3. Überflüssige Formatierungen & Stile",
        "Leere formatierte Zeilen/Spalten kürzen (Ghost cells & Dimension)",
        "Ungenutzte Stile bereinigen & zusammenführen (styles.xml cellXfs)",
        "Ungenutzte Zeichenketten entfernen (xl/sharedStrings.xml)",
        "4. Systemmüll & Sonstiges",
        "Fehlerhafte Namen (#REF!) entfernen", "Überflüssige printerSettings entfernen",
        "calcChain.xml zurücksetzen", "Verstecktes CustomXML entfernen", "Alle Kommentare entfernen",
        "Bereit — Excel-Datei (.xlsx / .xlsm) auswählen oder hierher ziehen.",
        "Optimierung starten", "Öffnen", "Ordner",
        "Dateien hinzu", "Ordner hinzu", "Leeren", "Alle optimieren",
        "Profil für alle Dateien im Stapel:",
        "Keine Dateien in der Warteschlange.\r\nKlicken Sie auf „Dateien hinzu“, „Ordner hinzu“ oder ziehen Sie Dateien hierher!",
        "Schritt 1: Oben eine Excel-Datei wählen — dann unten direkt ein Werkzeug ausführen.",
        "Gewählt: ", "   —   Unten auf ein Werkzeug klicken zum sofortigen Starten!",
        "Ausgabe & Protokoll (Sicher — Originaldateien werden nie überschrieben)", "Ausgabe öffnen",
        "Anleitung:\r\n  Schritt 1: Oben eine Excel-Datei wählen (geteilt mit Tab 1).\r\n  Schritt 2: Eines der 6 Werkzeuge anklicken!",
        new[] { "1. Blätter teilen", "2. Bilder & OLE extrahieren", "3. Alle einblenden", "4. Formeln → Werte", "5. Hyperlinks löschen", "6. Mappen zusammenführen" },
        new[] {
            "Teilt jedes Blatt in eine eigene .xlsx-Datei mit 100% Formaten, Bildern, Diagrammen & Formeln.",
            "Extrahiert alle eingebetteten Bilder (xl/media) und OLE-Dateien (xl/embeddings) in einen Ordner.",
            "Blendet alle versteckten Blätter (hidden & veryHidden) mit einem Klick wieder ein.",
            "Entfernt Formeln (<f>) & externe Links und behält berechnete Werte (<v>) für schnelles Öffnen.",
            "Entfernt alle <hyperlinks> und behält dabei 100% des Zelltextes.",
            "Führt alle Blätter der gewählten Datei und weiterer Excel-Mappen in einer Datei zusammen."
        },
        new[] { "In Dateien teilen", "In Ordner extrahieren", "Alle einblenden", "In Werte umwandeln", "Hyperlinks löschen", "Dateien zusammenführen" }
    );

    private static readonly LangStrings Es = new(
        "Excel Doctor v4.0 — Optimización y Utilidades Excel (© hophuonglam@outlook.com)",
        "Excel Doctor — Reparación y Herramientas OOXML de Excel",
        "Arrastra archivos .xlsx / .xlsm aquí • Windows 7 / 8 / 10 / 11 • No sobrescribe el original",
        "© Copyright: hophuonglam@outlook.com   |   Excel Doctor v4.0 (Windows 7 / 8 / 10 / 11)",
        "Analizar y Reparar", "Modo por lotes", "Utilidades Excel",
        "Elegir archivo Excel", "Aplicar recomendación",
        "Ningún archivo seleccionado — haz clic a la izquierda o arrastra un .xlsx / .xlsm...",
        "Tamaño original", "Imágenes (xl/media)", "Formas / 0x0", "Celdas / XF",
        "Desglose de componentes internos OOXML",
        "Selecciona o arrastra un libro Excel para analizar su tamaño interno...",
        "Imágenes (xl/media)", "Hojas (XML)", "Objetos / Shapes / VML", "Archivos OLE",
        "Estilos (styles.xml)", "Cadenas (SharedStrings)", "PivotCache / Tablas", "Ajustes de impresora",
        "CustomXML oculto", "Comentarios (Comments)", "Otros elementos",
        "Diagnóstico y Consejos", "Detalle Hojas", "Registro",
        "Selecciona o arrastra un archivo Excel (.xlsx / .xlsm) para ejecutar el diagnóstico OOXML automático.",
        "Aún no se ha ejecutado ninguna optimización.",
        "Selecciona las hojas a procesar (desmarca para omitir):",
        "Perfiles inteligentes y Opciones",
        "Seguro", "Equilibrado", "Máx. ligero", "Solo datos",
        "► Seguro: Elimina objetos 0x0, celdas fantasma, estilos sin uso y #REF! — conserva 100% imágenes.",
        "► Equilibrado: Comprime imágenes (1600px, 75% JPEG, PNG alfa), limpia celdas y estilos (Recomendado).",
        "► Máx. ligero: Compresión fuerte (1024px, 65%), quita Shapes/Controles/OLE (mantiene imágenes y gráficos).",
        "► Solo datos: Quita todos los Drawings/Imágenes/Controles/OLE — conserva 100% datos y fórmulas.",
        "► Personalizado: Usando las opciones marcadas manualmente abajo.",
        "1. Compresión de imágenes (xl/media)", "Comprimir imágenes incrustadas (nitidez y menor tamaño)",
        "Dimensión máx. (px):", "Calidad JPEG:", "0 (Original)",
        "Convertir PNG/BMP/TIFF opacos a JPEG (conserva PNG transparente)",
        "2. Eliminar Objetos / Shapes / Controles / OLE",
        "Eliminar objetos ocultos / 0x0 (muy seguro)",
        "Eliminar todas las formas / cuadros de texto (mantiene imágenes y gráficos)",
        "Eliminar TODOS los Drawings e imágenes incrustadas (solo datos)",
        "Eliminar controles de formulario y ActiveX (mantiene VML de comentarios)",
        "Eliminar objetos OLE incrustados (PDF, Word, Excel...)",
        "3. Rangos vacíos con formato y Estilos",
        "Recortar filas/columnas vacías con formato (Ghost cells y Dimension)",
        "Unificar y limpiar estilos sin uso (styles.xml cellXfs)",
        "Limpiar cadenas no usadas (xl/sharedStrings.xml)",
        "4. Basura del sistema y Otros",
        "Eliminar nombres definidos rotos (#REF!)", "Eliminar printerSettings redundantes",
        "Restablecer calcChain.xml", "Eliminar CustomXML oculto", "Eliminar todos los comentarios",
        "Listo — Selecciona o arrastra un archivo Excel (.xlsx / .xlsm).",
        "Iniciar optimización", "Abrir", "Carpeta",
        "Añadir archivos", "Añadir carpeta", "Limpiar", "Optimizar todo",
        "Perfil aplicado al lote:",
        "No hay archivos en cola.\r\nHaz clic en 'Añadir archivos', 'Añadir carpeta' o arrastra archivos aquí.",
        "Paso 1: Elige un archivo Excel a la izquierda — luego ejecuta cualquier utilidad abajo.",
        "Seleccionado: ", "   —   ¡Haz clic en cualquier utilidad abajo para ejecutar!",
        "Salida y Registro (Seguro — nunca sobrescribe el archivo original)", "Abrir resultado",
        "Guía:\r\n  Paso 1: Elige un archivo Excel arriba (compartido con la Pestaña 1).\r\n  Paso 2: Haz clic en cualquiera de las 6 utilidades.",
        new[] { "1. Dividir por Hojas", "2. Extraer Imágenes y OLE", "3. Mostrar hojas ocultas", "4. Fórmulas → Valores", "5. Eliminar Hyperlinks", "6. Combinar libros Excel" },
        new[] {
            "Divide cada hoja en un archivo .xlsx independiente conservando estilos, imágenes, gráficos y fórmulas.",
            "Extrae todas las imágenes (xl/media) y archivos OLE (xl/embeddings) a una carpeta.",
            "Muestra todas las hojas ocultas (hidden y veryHidden) en un solo clic.",
            "Elimina fórmulas (<f>) y vínculos externos manteniendo los valores (<v>) para abrir al instante.",
            "Elimina todos los <hyperlinks> conservando el 100% del texto de las celdas.",
            "Combina las hojas del archivo activo y otros libros Excel en un solo archivo."
        },
        new[] { "Dividir en archivos", "Extraer a carpeta", "Mostrar hojas ocultas", "Convertir a valores", "Eliminar enlaces", "Elegir archivos a unir" }
    );
}
