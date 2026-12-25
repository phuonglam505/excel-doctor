using System.Collections.Generic;

namespace ExcelDoctor.Core;

public enum SmartPreset
{
    Safe = 0,
    Balanced = 1,
    MaxShrink = 2,
    DataOnly = 3,
    Custom = 4
}

public sealed class CleanOptions
{
    public bool CompressImages { get; set; } = true;
    public int ImageMaxDimension { get; set; } = 1600;
    public int ImageJpegQuality { get; set; } = 75;
    public bool ConvertOpaquePngToJpeg { get; set; } = true;

    public bool RemovePhantomObjects { get; set; } = true;
    public bool RemoveAllShapes { get; set; } = false;
    public bool RemoveAllDrawings { get; set; } = false;
    public bool RemoveFormAndActiveX { get; set; } = false;
    public bool RemoveOleEmbeddings { get; set; } = false;

    public bool TrimExcessCells { get; set; } = true;
    public bool CleanUnusedStyles { get; set; } = true;
    public bool CleanSharedStrings { get; set; } = true;

    public bool CleanBrokenNames { get; set; } = true;
    public bool CleanPrinterSettings { get; set; } = true;
    public bool CleanCalcChain { get; set; } = true;
    public bool CleanCustomXml { get; set; } = false;
    public bool RemoveComments { get; set; } = false;

    public HashSet<string>? SelectedSheets { get; set; }

    public static CleanOptions FromPreset(SmartPreset preset) => preset switch
    {
        SmartPreset.Safe => new CleanOptions
        {
            CompressImages = false,
            RemovePhantomObjects = true,
            RemoveAllShapes = false,
            RemoveAllDrawings = false,
            RemoveFormAndActiveX = false,
            RemoveOleEmbeddings = false,
            TrimExcessCells = true,
            CleanUnusedStyles = true,
            CleanSharedStrings = true,
            CleanBrokenNames = true,
            CleanPrinterSettings = true,
            CleanCalcChain = true,
            CleanCustomXml = false,
            RemoveComments = false
        },
        SmartPreset.MaxShrink => new CleanOptions
        {
            CompressImages = true,
            ImageMaxDimension = 1024,
            ImageJpegQuality = 65,
            ConvertOpaquePngToJpeg = true,
            RemovePhantomObjects = true,
            RemoveAllShapes = true,
            RemoveAllDrawings = false,
            RemoveFormAndActiveX = true,
            RemoveOleEmbeddings = true,
            TrimExcessCells = true,
            CleanUnusedStyles = true,
            CleanSharedStrings = true,
            CleanBrokenNames = true,
            CleanPrinterSettings = true,
            CleanCalcChain = true,
            CleanCustomXml = true,
            RemoveComments = false
        },
        SmartPreset.DataOnly => new CleanOptions
        {
            CompressImages = false,
            RemovePhantomObjects = true,
            RemoveAllShapes = true,
            RemoveAllDrawings = true,
            RemoveFormAndActiveX = true,
            RemoveOleEmbeddings = true,
            TrimExcessCells = true,
            CleanUnusedStyles = true,
            CleanSharedStrings = true,
            CleanBrokenNames = true,
            CleanPrinterSettings = true,
            CleanCalcChain = true,
            CleanCustomXml = true,
            RemoveComments = false
        },
        _ => new CleanOptions
        {
            CompressImages = true,
            ImageMaxDimension = 1600,
            ImageJpegQuality = 75,
            ConvertOpaquePngToJpeg = true,
            RemovePhantomObjects = true,
            RemoveAllShapes = false,
            RemoveAllDrawings = false,
            RemoveFormAndActiveX = false,
            RemoveOleEmbeddings = false,
            TrimExcessCells = true,
            CleanUnusedStyles = true,
            CleanSharedStrings = true,
            CleanBrokenNames = true,
            CleanPrinterSettings = true,
            CleanCalcChain = true,
            CleanCustomXml = false,
            RemoveComments = false
        }
    };
}

public sealed class ImageInfo
{
    public string Path { get; set; } = "";
    public string Filename { get; set; } = "";
    public string Ext { get; set; } = "";
    public long SizeBytes { get; set; }
    public int Width { get; set; }
    public int Height { get; set; }
    public bool HasAlpha { get; set; }
}

public sealed class SheetAnalysis
{
    public string Name { get; set; } = "";
    public string XmlPath { get; set; } = "";
    public string HiddenState { get; set; } = ""; // "", "hidden", "veryHidden"
    public long XmlSizeBytes { get; set; }
    public string DeclaredDimension { get; set; } = "";
    public int ActualMaxRow { get; set; }
    public int ActualMaxCol { get; set; }
    public int TotalRowElements { get; set; }
    public int EmptyStyledCellsOutside { get; set; }
    public int TotalShapes { get; set; }
    public int PhantomShapes { get; set; }
    public int PictureCount { get; set; }
    public int ControlCount { get; set; }
    public int OleCount { get; set; }
    public int CommentCount { get; set; }
}

public sealed class FileAnalysis
{
    public string FilePath { get; set; } = "";
    public long FileSizeBytes { get; set; }
    public long UncompressedSizeBytes { get; set; }
    public int EntryCount { get; set; }
    public Dictionary<string, long> CategorySizes { get; } = new();
    public List<SheetAnalysis> Sheets { get; } = new();
    public List<ImageInfo> Images { get; } = new();
    public int TotalStylesXf { get; set; }
    public int TotalCellStyles { get; set; }
    public int TotalDefinedNames { get; set; }
    public int BrokenDefinedNames { get; set; }
    public int SharedStringsCount { get; set; }
    public int EmbeddingCount { get; set; }
    public int ActiveXCount { get; set; }
    public int PrinterSettingsCount { get; set; }
    public int CustomXmlCount { get; set; }
    public List<string> Recommendations { get; } = new();
    public SmartPreset RecommendedPreset { get; set; } = SmartPreset.Balanced;
    public string RecommendedReason { get; set; } = "";
    public CleanOptions RecommendedOptions { get; set; } = new();
}

public sealed class CleanStats
{
    public int ImagesCompressed { get; set; }
    public int ImagesConvertedToJpeg { get; set; }
    public long ImagesBytesSaved { get; set; }
    public int PhantomObjectsRemoved { get; set; }
    public int ShapesRemoved { get; set; }
    public int DrawingsRemoved { get; set; }
    public int ControlsRemoved { get; set; }
    public int OleRemoved { get; set; }
    public int ExcessRowsRemoved { get; set; }
    public int ExcessCellsRemoved { get; set; }
    public int StylesBefore { get; set; }
    public int StylesAfter { get; set; }
    public int SharedStringsBefore { get; set; }
    public int SharedStringsAfter { get; set; }
    public int BrokenNamesRemoved { get; set; }
    public int PrinterSettingsRemoved { get; set; }
    public bool CalcChainRemoved { get; set; }
    public int CustomXmlRemoved { get; set; }
    public int CommentsRemoved { get; set; }
}

public sealed class CleanResult
{
    public string InputPath { get; set; } = "";
    public string OutputPath { get; set; } = "";
    public bool Success { get; set; }
    public long OriginalSizeBytes { get; set; }
    public long NewSizeBytes { get; set; }
    public double ElapsedSeconds { get; set; }
    public CleanStats Stats { get; } = new();
    public List<string> Logs { get; } = new();
    public string ErrorMessage { get; set; } = "";

    public long SavedBytes => OriginalSizeBytes > NewSizeBytes ? OriginalSizeBytes - NewSizeBytes : 0;
    public double ReductionPercent => OriginalSizeBytes > 0
        ? (OriginalSizeBytes - NewSizeBytes) * 100.0 / OriginalSizeBytes
        : 0.0;
}

public sealed class ToolResult
{
    public bool Success { get; set; }
    public string Summary { get; set; } = "";
    public string OutputPath { get; set; } = "";
    public List<string> Logs { get; } = new();
    public string ErrorMessage { get; set; } = "";
}
