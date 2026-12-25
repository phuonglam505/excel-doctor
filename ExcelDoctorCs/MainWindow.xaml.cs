using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Interop;
using System.Windows.Media;
using ExcelDoctor.Core;
using Microsoft.Win32;

namespace ExcelDoctor;

public partial class MainWindow : Window
{
    private LangId _lang = LangId.VI;
    private SmartPreset _activePreset = SmartPreset.Balanced;
    private int _activeTab = 0;
    private bool _suppressUiEvents = true;
    private bool _isBusy;

    private string? _currentFile;
    private FileAnalysis? _currentAnalysis;
    private string? _lastOutputPath;
    private string? _lastToolOutput;
    private readonly List<string> _batchFiles = new();
    private readonly Dictionary<string, CheckBox> _sheetChecks = new();

    public MainWindow(string? initialFile = null, int initialTab = 0)
    {
        InitializeComponent();

        _suppressUiEvents = true;
        foreach (var name in I18n.DisplayNames) CmbLang.Items.Add(name);
        _lang = I18n.LoadSaved();
        CmbLang.SelectedIndex = (int)_lang;
        _suppressUiEvents = false;

        ApplyPreset(SmartPreset.Balanced);
        ApplyLanguage(_lang, persist: false);

        if (initialTab is >= 0 and <= 2) SwitchNavTab(initialTab);
        if (!string.IsNullOrEmpty(initialFile) && File.Exists(initialFile))
            Loaded += async (_, _) => await LoadAndAnalyzeSingleFileAsync(initialFile);
    }

    private void SwitchNavTab(int tab)
    {
        _activeTab = tab;
        ViewSingle.Visibility = _activeTab == 0 ? Visibility.Visible : Visibility.Collapsed;
        ViewBatch.Visibility  = _activeTab == 1 ? Visibility.Visible : Visibility.Collapsed;
        ViewTools.Visibility  = _activeTab == 2 ? Visibility.Visible : Visibility.Collapsed;

        var primary = (Style)FindResource("PrimaryButton");
        var secondary = (Style)FindResource("SecondaryButton");
        BtnNavSingle.Style = _activeTab == 0 ? primary : secondary;
        BtnNavBatch.Style  = _activeTab == 1 ? primary : secondary;
        BtnNavTools.Style  = _activeTab == 2 ? primary : secondary;
    }

    private void CmbLang_SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (_suppressUiEvents || CmbLang.SelectedIndex < 0) return;
        ApplyLanguage((LangId)CmbLang.SelectedIndex, persist: true);
    }

    private void ApplyLanguage(LangId id, bool persist)
    {
        _lang = id;
        if (persist) I18n.Save(id);
        var L = I18n.Get(id);

        Title = L.WinTitle;
        TxtHdrTitle.Text = L.HdrTitle;
        TxtHdrSub.Text = L.HdrSub;
        TxtFooter.Text = L.Footer;

        LblNavSingle.Text = L.TabSingle;
        LblNavBatch.Text = L.TabBatch;
        LblNavTools.Text = L.TabTools;

        LblPickFile.Text = L.BtnPickFile;
        LblAutoRec.Text = L.BtnAutoRec;
        if (string.IsNullOrEmpty(_currentFile)) LblFilePath.Text = L.PlaceholderNoFile;

        LblKpiSize.Text = L.KpiSize;
        LblKpiImages.Text = L.KpiImages;
        LblKpiObjects.Text = L.KpiObjects;
        LblKpiBloat.Text = L.KpiBloat;

        LblBreakdownTitle.Text = L.BreakdownTitle;
        if (_currentAnalysis == null && LblBreakdownEmpty != null) LblBreakdownEmpty.Text = L.BreakdownEmpty;

        SubTabDiag.Header = L.SubDiag;
        SubTabSheets.Header = L.SubSheets;
        SubTabLog.Header = L.SubLog;
        if (_currentAnalysis == null) TxtRecommendations.Text = L.DiagEmpty;
        if (string.IsNullOrEmpty(_lastOutputPath)) TxtLog.Text = L.LogEmpty;

        LblRightTitle.Text = L.RightTitle;
        UpdatePresetButtonLabels();
        UpdatePresetHintText();

        LblSec1.Text = L.Sec1Images;
        ChkCompressImages.Content = L.ChkCompressImg;
        LblMaxDim.Text = L.LblMaxDim;
        LblQuality.Text = $"{L.LblQualityPrefix} {(int)Math.Round(SliderQuality.Value)}%";
        CmbDimOrig.Content = L.DimKeepOrig;
        ChkConvertPng.Content = L.ChkConvertPng;

        LblSec2.Text = L.Sec2Objects;
        ChkRmPhantom.Content = L.ChkRmPhantom;
        ChkRmAllShapes.Content = L.ChkRmShapes;
        ChkRmAllDrawings.Content = L.ChkRmDrawings;
        ChkRmControls.Content = L.ChkRmControls;
        ChkRmOle.Content = L.ChkRmOle;

        LblSec3.Text = L.Sec3Bloat;
        ChkTrimCells.Content = L.ChkTrimCells;
        ChkCleanStyles.Content = L.ChkCleanStyles;
        ChkCleanStrings.Content = L.ChkCleanStrings;

        LblSec4.Text = L.Sec4Junk;
        ChkCleanNames.Content = L.ChkCleanNames;
        ChkCleanPrinter.Content = L.ChkCleanPrinter;
        ChkCleanCalc.Content = L.ChkCleanCalc;
        ChkCleanCustomXml.Content = L.ChkCleanCxml;
        ChkRmComments.Content = L.ChkRmComments;

        if (!_isBusy && string.IsNullOrEmpty(_lastOutputPath)) LblStatus.Text = L.StatusReady;
        LblRunSingle.Text = L.BtnRunSingle;
        LblOpenFile.Text = L.BtnOpenFile;
        LblOpenFolder.Text = L.BtnOpenFolder;

        LblBatchFiles.Text = L.BtnBatchFiles;
        LblBatchFolder.Text = L.BtnBatchFolder;
        LblBatchClear.Text = L.BtnBatchClear;
        LblBatchRun.Text = L.BtnBatchRun;
        LblBatchPreset.Text = L.BatchPresetLbl;
        if (_batchFiles.Count == 0) TxtBatchLog.Text = L.BatchEmpty;

        LblToolPickFile.Text = L.BtnPickFile;
        UpdateToolFileBanner();
        LblToolsLogHdr.Text = L.ToolsLogHdr;
        LblToolOpenOut.Text = L.BtnToolOpenOut;
        if (string.IsNullOrEmpty(_lastToolOutput) && string.IsNullOrEmpty(_currentFile))
            TxtToolLog.Text = L.ToolsGuide;

        TextBlock[] tTitles = { LblToolTitle0, LblToolTitle1, LblToolTitle2, LblToolTitle3, LblToolTitle4, LblToolTitle5 };
        TextBlock[] tDescs = { LblToolDesc0, LblToolDesc1, LblToolDesc2, LblToolDesc3, LblToolDesc4, LblToolDesc5 };
        Button[] tBtns = { BtnTool0, BtnTool1, BtnTool2, BtnTool3, BtnTool4, BtnTool5 };
        for (int i = 0; i < 6; i++)
        {
            tTitles[i].Text = L.ToolTitles[i];
            tDescs[i].Text = L.ToolDescs[i];
            tBtns[i].Content = L.ToolBtns[i];
        }

        if (_currentAnalysis != null)
        {
            RenderBreakdown(_currentAnalysis);
            RenderDiagnosticsAndSheets(_currentAnalysis);
        }
        if (_batchFiles.Count > 0 && !_isBusy) RefreshBatchPreview();
    }

    private void UpdateToolFileBanner()
    {
        var L = I18n.Get(_lang);
        bool vi = _lang == LangId.VI;
        if (string.IsNullOrEmpty(_currentFile))
        {
            LblToolFileStatus.Text = L.ToolsPickHint;
            LblToolFileStatus.Foreground = (Brush)FindResource("TextMuted");
            LblToolFileStatus.FontWeight = FontWeights.Normal;
        }
        else
        {
            string info = $"{L.ToolsReadyPrefix}{Path.GetFileName(_currentFile)}";
            if (_currentAnalysis != null)
                info += vi
                    ? $"  ({OoxmlUtils.FormatSize(_currentAnalysis.FileSizeBytes)} • {_currentAnalysis.Sheets.Count} trang tính)"
                    : $"  ({OoxmlUtils.FormatSize(_currentAnalysis.FileSizeBytes)} • {_currentAnalysis.Sheets.Count} sheets)";
            info += L.ToolsReadySuffix;
            LblToolFileStatus.Text = info;
            LblToolFileStatus.Foreground = (Brush)FindResource("PrimaryGreen");
            LblToolFileStatus.FontWeight = FontWeights.SemiBold;
        }
    }

    private void BtnNav_Click(object sender, RoutedEventArgs e)
    {
        if (_isBusy || sender is not Button btn) return;
        _activeTab = int.Parse(btn.Tag?.ToString() ?? "0");
        ViewSingle.Visibility = _activeTab == 0 ? Visibility.Visible : Visibility.Collapsed;
        ViewBatch.Visibility  = _activeTab == 1 ? Visibility.Visible : Visibility.Collapsed;
        ViewTools.Visibility  = _activeTab == 2 ? Visibility.Visible : Visibility.Collapsed;

        var primary = (Style)FindResource("PrimaryButton");
        var secondary = (Style)FindResource("SecondaryButton");
        BtnNavSingle.Style = _activeTab == 0 ? primary : secondary;
        BtnNavBatch.Style  = _activeTab == 1 ? primary : secondary;
        BtnNavTools.Style  = _activeTab == 2 ? primary : secondary;
    }

    private void UpdatePresetButtonLabels()
    {
        var L = I18n.Get(_lang);
        string[] names = { L.PresetSafe, L.PresetBal, L.PresetMax, L.PresetData };
        TextBlock[] lbls = { LblPresetSafe, LblPresetBal, LblPresetMax, LblPresetData };
        Button[] pills = { BtnPresetSafe, BtnPresetBal, BtnPresetMax, BtnPresetData };
        Button[] bpills = { BtnBPreset0, BtnBPreset1, BtnBPreset2, BtnBPreset3 };

        var greenSoft = (Brush)FindResource("GreenSoft");
        var greenBright = (Brush)FindResource("GreenBright");
        var greenDark = (Brush)FindResource("PrimaryGreen");
        var neutralBg = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#F8FAFC"));
        var neutralBd = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#CBD5E1"));
        var darkText = (Brush)FindResource("TextPrimary");

        for (int i = 0; i < 4; i++)
        {
            bool isRec = _currentAnalysis != null && (int)_currentAnalysis.RecommendedPreset == i;
            lbls[i].Text = isRec ? $"★ {names[i]}" : names[i];
            bpills[i].Content = names[i];

            bool active = (int)_activePreset == i;
            foreach (var b in new[] { pills[i], bpills[i] })
            {
                b.Background = active ? greenSoft : neutralBg;
                b.BorderBrush = active ? greenBright : neutralBd;
                b.BorderThickness = active ? new Thickness(1.8) : new Thickness(1);
                b.Foreground = active ? greenDark : darkText;
                b.FontWeight = active ? FontWeights.Bold : FontWeights.Medium;
            }
        }
    }

    private void UpdatePresetHintText()
    {
        var L = I18n.Get(_lang);
        LblPresetHint.Text = _activePreset switch
        {
            SmartPreset.Safe => L.HintSafe,
            SmartPreset.Balanced => L.HintBal,
            SmartPreset.MaxShrink => L.HintMax,
            SmartPreset.DataOnly => L.HintData,
            _ => L.HintCustom
        };
    }

    private void ApplyPreset(SmartPreset preset)
    {
        _suppressUiEvents = true;
        _activePreset = preset;
        var o = CleanOptions.FromPreset(preset);
        ChkCompressImages.IsChecked = o.CompressImages;
        SliderQuality.Value = o.ImageJpegQuality;
        CmbMaxDim.SelectedIndex = o.ImageMaxDimension switch
        {
            800 => 0, 1024 => 1, 1280 => 2, 1600 => 3, 2048 => 4, _ => 5
        };
        ChkConvertPng.IsChecked = o.ConvertOpaquePngToJpeg;
        ChkRmPhantom.IsChecked = o.RemovePhantomObjects;
        ChkRmAllShapes.IsChecked = o.RemoveAllShapes;
        ChkRmAllDrawings.IsChecked = o.RemoveAllDrawings;
        ChkRmControls.IsChecked = o.RemoveFormAndActiveX;
        ChkRmOle.IsChecked = o.RemoveOleEmbeddings;
        ChkTrimCells.IsChecked = o.TrimExcessCells;
        ChkCleanStyles.IsChecked = o.CleanUnusedStyles;
        ChkCleanStrings.IsChecked = o.CleanSharedStrings;
        ChkCleanNames.IsChecked = o.CleanBrokenNames;
        ChkCleanPrinter.IsChecked = o.CleanPrinterSettings;
        ChkCleanCalc.IsChecked = o.CleanCalcChain;
        ChkCleanCustomXml.IsChecked = o.CleanCustomXml;
        ChkRmComments.IsChecked = o.RemoveComments;
        LblQuality.Text = $"{I18n.Get(_lang).LblQualityPrefix} {(int)Math.Round(SliderQuality.Value)}%";
        _suppressUiEvents = false;

        UpdatePresetButtonLabels();
        UpdatePresetHintText();
    }

    private void BtnPreset_Click(object sender, RoutedEventArgs e)
    {
        if (sender is Button b && int.TryParse(b.Tag?.ToString(), out int idx))
            ApplyPreset((SmartPreset)idx);
    }

    private void OptCheck_Changed(object sender, RoutedEventArgs e)
    {
        if (_suppressUiEvents || !IsLoaded) return;
        _activePreset = SmartPreset.Custom;
        UpdatePresetButtonLabels();
        UpdatePresetHintText();
    }

    private void OptCombo_Changed(object sender, SelectionChangedEventArgs e)
    {
        if (_suppressUiEvents || !IsLoaded) return;
        _activePreset = SmartPreset.Custom;
        UpdatePresetButtonLabels();
        UpdatePresetHintText();
    }

    private void SliderQuality_ValueChanged(object sender, RoutedPropertyChangedEventArgs<double> e)
    {
        if (LblQuality != null)
            LblQuality.Text = $"{I18n.Get(_lang).LblQualityPrefix} {(int)Math.Round(e.NewValue)}%";
        if (!_suppressUiEvents && IsLoaded)
        {
            _activePreset = SmartPreset.Custom;
            UpdatePresetButtonLabels();
            UpdatePresetHintText();
        }
    }

    // ------------------------------------------------------------------
    // DRAG & DROP
    // ------------------------------------------------------------------
    private void Window_DragOver(object sender, DragEventArgs e)
    {
        e.Effects = e.Data.GetDataPresent(DataFormats.FileDrop) ? DragDropEffects.Copy : DragDropEffects.None;
        e.Handled = true;
    }

    private async void Window_Drop(object sender, DragEventArgs e)
    {
        if (_isBusy || !e.Data.GetDataPresent(DataFormats.FileDrop)) return;
        if (e.Data.GetData(DataFormats.FileDrop) is not string[] dropped || dropped.Length == 0) return;

        var excelFiles = new List<string>();
        foreach (var p in dropped)
        {
            if (Directory.Exists(p))
            {
                foreach (var f in Directory.EnumerateFiles(p))
                    if (IsSupportedExcel(f)) excelFiles.Add(f);
            }
            else if (IsSupportedExcel(p)) excelFiles.Add(p);
        }

        if (excelFiles.Count == 0)
        {
            MessageBox.Show("Vui lòng kéo thả file Excel định dạng .xlsx hoặc .xlsm!", "Excel Doctor", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        if (excelFiles.Count == 1 && _activeTab != 1)
        {
            await LoadAndAnalyzeSingleFileAsync(excelFiles[0]);
        }
        else
        {
            BtnNav_Click(BtnNavBatch, new RoutedEventArgs());
            foreach (var f in excelFiles)
                if (!_batchFiles.Contains(f, StringComparer.OrdinalIgnoreCase)) _batchFiles.Add(f);
            RefreshBatchPreview();
        }
    }

    private static bool IsSupportedExcel(string path)
    {
        string name = Path.GetFileName(path);
        if (name.StartsWith("~$")) return false;
        return Path.GetExtension(path).ToLowerInvariant() is ".xlsx" or ".xlsm" or ".xltx" or ".xltm";
    }

    // ------------------------------------------------------------------
    // SINGLE FILE ANALYSIS & CLEANING
    // ------------------------------------------------------------------
    private async void BtnPickFile_Click(object sender, RoutedEventArgs e)
    {
        if (_isBusy) return;
        bool vi = _lang == LangId.VI;
        var dlg = new OpenFileDialog
        {
            Title = I18n.Get(_lang).BtnPickFile,
            Filter = vi
                ? "File Excel (*.xlsx;*.xlsm;*.xltx;*.xltm)|*.xlsx;*.xlsm;*.xltx;*.xltm|Tất cả file (*.*)|*.*"
                : "Excel Files (*.xlsx;*.xlsm;*.xltx;*.xltm)|*.xlsx;*.xlsm;*.xltx;*.xltm|All Files (*.*)|*.*"
        };
        if (dlg.ShowDialog() == true)
            await LoadAndAnalyzeSingleFileAsync(dlg.FileName);
    }

    private async Task LoadAndAnalyzeSingleFileAsync(string path)
    {
        _currentFile = path;
        LblFilePath.Text = path;
        LblFilePath.Foreground = (Brush)FindResource("TextPrimary");
        LblFilePath.FontWeight = FontWeights.SemiBold;
        LblResultBanner.Visibility = Visibility.Collapsed;

        SetBusy(true, "Đang phân tích cấu trúc OOXML...");
        PbSingle.IsIndeterminate = true;

        try
        {
            var analysis = await Task.Run(() => ExcelAnalyzer.Analyze(path));
            RenderAnalysis(analysis);
        }
        catch (Exception ex)
        {
            _currentFile = null;
            _currentAnalysis = null;
            LblStatus.Text = ex.Message;
            MessageBox.Show(ex.Message, "Excel Doctor", MessageBoxButton.OK, MessageBoxImage.Warning);
        }
        finally
        {
            PbSingle.IsIndeterminate = false;
            PbSingle.Value = 0;
            SetBusy(false);
        }
    }

    private void SetBusy(bool busy, string? status = null)
    {
        _isBusy = busy;
        if (status != null) LblStatus.Text = status;

        bool hasAnalysis = _currentAnalysis != null;
        bool hasFile = !string.IsNullOrEmpty(_currentFile);

        BtnPickFile.IsEnabled = !busy;
        BtnToolPickFile.IsEnabled = !busy;
        BtnAutoRecommend.IsEnabled = !busy && hasAnalysis;
        BtnRunSingle.IsEnabled = !busy && hasAnalysis;
        BtnOpenFile.IsEnabled = !busy && !string.IsNullOrEmpty(_lastOutputPath) && File.Exists(_lastOutputPath);
        BtnOpenFolder.IsEnabled = BtnOpenFile.IsEnabled;
        BtnBatchRun.IsEnabled = !busy;

        Button[] tools = { BtnTool0, BtnTool1, BtnTool2, BtnTool3, BtnTool4, BtnTool5 };
        for (int i = 0; i < 6; i++) tools[i].IsEnabled = !busy && (i == 5 || hasFile);
        BtnToolOpenOut.IsEnabled = !busy && !string.IsNullOrEmpty(_lastToolOutput);
    }

    private void RenderAnalysis(FileAnalysis a)
    {
        _currentAnalysis = a;
        ApplyPreset(a.RecommendedPreset);
        UpdateToolFileBanner();

        int totalShapes = a.Sheets.Sum(s => s.TotalShapes);
        int totalPhantoms = a.Sheets.Sum(s => s.PhantomShapes);
        int totalExcess = a.Sheets.Sum(s => s.EmptyStyledCellsOutside);
        long totalImgBytes = a.Images.Sum(i => i.SizeBytes);

        KpiSize.Text = OoxmlUtils.FormatSize(a.FileSizeBytes);
        KpiImages.Text = $"{a.Images.Count} ({OoxmlUtils.FormatSize(totalImgBytes)})";
        KpiObjects.Text = $"{totalShapes:N0} / {totalPhantoms:N0}";
        KpiBloat.Text = $"{totalExcess:N0} / {a.TotalStylesXf:N0} xf";

        RenderBreakdown(a);
        RenderDiagnosticsAndSheets(a);

        bool vi = _lang == LangId.VI;
        LblStatus.Text = vi
            ? $"Phân tích xong! ({a.Sheets.Count} trang tính, {OoxmlUtils.FormatSize(a.FileSizeBytes)})"
            : $"Analysis complete! ({a.Sheets.Count} sheets, {OoxmlUtils.FormatSize(a.FileSizeBytes)})";
        TxtToolLog.Text = vi
            ? $"Đã sẵn sàng file: {Path.GetFileName(a.FilePath)} ({OoxmlUtils.FormatSize(a.FileSizeBytes)}, {a.Sheets.Count} trang tính).\r\nBấm trực tiếp các tiện ích ở phía trên để chạy ngay!"
            : $"Ready: {Path.GetFileName(a.FilePath)} ({OoxmlUtils.FormatSize(a.FileSizeBytes)}, {a.Sheets.Count} sheets).\r\nClick any utility above to execute immediately!";
    }

    private void RenderDiagnosticsAndSheets(FileAnalysis a)
    {
        bool vi = _lang == LangId.VI;
        TxtRecommendations.Text = I18n.BuildDiagnosticsReport(_lang, a);

        var prevChecked = _sheetChecks.ToDictionary(kv => kv.Key, kv => kv.Value.IsChecked == true);
        SheetsPanel.Children.Clear();
        _sheetChecks.Clear();
        SheetsPanel.Children.Add(new TextBlock
        {
            Text = I18n.Get(_lang).SheetsTip,
            FontWeight = FontWeights.SemiBold,
            FontSize = 12,
            Margin = new Thickness(4, 2, 4, 8)
        });

        foreach (var sh in a.Sheets)
        {
            string hTag = vi
                ? (sh.HiddenState == "hidden" ? " [Đang ẩn]" : sh.HiddenState == "veryHidden" ? " [Ẩn sâu - veryHidden]" : "")
                : (sh.HiddenState == "hidden" ? " [Hidden]" : sh.HiddenState == "veryHidden" ? " [veryHidden]" : "");
            string dimTxt = string.IsNullOrEmpty(sh.DeclaredDimension) ? "?" : sh.DeclaredDimension;
            string summary = vi
                ? $"{sh.Name}{hTag}  —  XML: {OoxmlUtils.FormatSize(sh.XmlSizeBytes)} | Dữ liệu: {sh.ActualMaxRow}×{sh.ActualMaxCol} (Vùng khai báo: {dimTxt}) | Ô thừa (Ghost): {sh.EmptyStyledCellsOutside:N0} | Shapes: {sh.TotalShapes} ({sh.PhantomShapes} ẩn 0x0) | Ảnh: {sh.PictureCount}"
                : $"{sh.Name}{hTag}  —  XML: {OoxmlUtils.FormatSize(sh.XmlSizeBytes)} | Data: {sh.ActualMaxRow}x{sh.ActualMaxCol} (Dim: {dimTxt}) | Ghost: {sh.EmptyStyledCellsOutside:N0} | Shapes: {sh.TotalShapes} ({sh.PhantomShapes} 0x0) | Media: {sh.PictureCount}";
            bool isChecked = !prevChecked.TryGetValue(sh.Name, out bool old) || old;
            var cb = new CheckBox { Content = summary, IsChecked = isChecked, FontSize = 12, Margin = new Thickness(6, 3, 4, 3) };
            _sheetChecks[sh.Name] = cb;
            SheetsPanel.Children.Add(cb);
        }
    }

    private void RenderBreakdown(FileAnalysis a)
    {
        var L = I18n.Get(_lang);
        var meta = new Dictionary<string, (string Label, string ColorHex)>
        {
            ["media"] = (L.CatMedia, "#2563EB"),
            ["worksheets"] = (L.CatWorksheets, "#10B981"),
            ["drawings"] = (L.CatDrawings, "#F59E0B"),
            ["embeddings"] = (L.CatEmbeddings, "#EF4444"),
            ["styles"] = (L.CatStyles, "#8B5CF6"),
            ["sharedStrings"] = (L.CatSharedStrings, "#06B6D4"),
            ["pivotCache"] = (L.CatPivot, "#EC4899"),
            ["printerSettings"] = (L.CatPrinter, "#6366F1"),
            ["customXml"] = (L.CatCustomXml, "#64748B"),
            ["comments"] = (L.CatComments, "#CA8A04"),
            ["other"] = (L.CatOther, "#94A3B8")
        };

        BreakdownPanel.Children.Clear();
        long totalCat = Math.Max(1, a.CategorySizes.Values.Sum());
        var topCats = a.CategorySizes.Where(kv => kv.Value > 0).OrderByDescending(kv => kv.Value).Take(6).ToList();

        foreach (var (key, val) in topCats)
        {
            double pct = val * 100.0 / totalCat;
            var m = meta.TryGetValue(key, out var found) ? found : (Label: key, ColorHex: "#3B82F6");

            var row = new Grid { Margin = new Thickness(0, 3, 0, 3) };
            row.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(195) });
            row.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
            row.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(140) });

            var lbl = new TextBlock { Text = m.Label, FontSize = 12, VerticalAlignment = VerticalAlignment.Center };
            Grid.SetColumn(lbl, 0);

            var bar = new ProgressBar
            {
                Style = (Style)FindResource("FluentProgress"),
                Minimum = 0,
                Maximum = 100,
                Value = Math.Max(2, Math.Min(100, pct)),
                Height = 9,
                Margin = new Thickness(6, 0, 8, 0),
                Foreground = new SolidColorBrush((Color)ColorConverter.ConvertFromString(m.ColorHex))
            };
            Grid.SetColumn(bar, 1);

            var valLbl = new TextBlock
            {
                Text = $"{OoxmlUtils.FormatSize(val)} ({pct:F1}%)",
                FontSize = 12,
                Foreground = (Brush)FindResource("TextMuted"),
                HorizontalAlignment = HorizontalAlignment.Right,
                VerticalAlignment = VerticalAlignment.Center
            };
            Grid.SetColumn(valLbl, 2);

            row.Children.Add(lbl);
            row.Children.Add(bar);
            row.Children.Add(valLbl);
            BreakdownPanel.Children.Add(row);
        }
    }

    private void BtnAutoRecommend_Click(object sender, RoutedEventArgs e)
    {
        if (_currentAnalysis == null) return;
        ApplyPreset(_currentAnalysis.RecommendedPreset);
    }

    private CleanOptions BuildOptionsFromUi(bool includeSheetSelection)
    {
        string dimText = (CmbMaxDim.SelectedItem as ComboBoxItem)?.Content?.ToString() ?? "1600";
        int maxDim = int.TryParse(dimText.Split(' ')[0], out int parsedDim) ? parsedDim : 1600;

        HashSet<string>? selectedSheets = null;
        if (includeSheetSelection && _sheetChecks.Count > 0)
        {
            var chosen = _sheetChecks.Where(kv => kv.Value.IsChecked == true).Select(kv => kv.Key).ToHashSet();
            if (chosen.Count < _sheetChecks.Count) selectedSheets = chosen;
        }

        return new CleanOptions
        {
            CompressImages = ChkCompressImages.IsChecked == true,
            ImageMaxDimension = maxDim,
            ImageJpegQuality = (int)Math.Round(SliderQuality.Value),
            ConvertOpaquePngToJpeg = ChkConvertPng.IsChecked == true,
            RemovePhantomObjects = ChkRmPhantom.IsChecked == true,
            RemoveAllShapes = ChkRmAllShapes.IsChecked == true,
            RemoveAllDrawings = ChkRmAllDrawings.IsChecked == true,
            RemoveFormAndActiveX = ChkRmControls.IsChecked == true,
            RemoveOleEmbeddings = ChkRmOle.IsChecked == true,
            TrimExcessCells = ChkTrimCells.IsChecked == true,
            CleanUnusedStyles = ChkCleanStyles.IsChecked == true,
            CleanSharedStrings = ChkCleanStrings.IsChecked == true,
            CleanBrokenNames = ChkCleanNames.IsChecked == true,
            CleanPrinterSettings = ChkCleanPrinter.IsChecked == true,
            CleanCalcChain = ChkCleanCalc.IsChecked == true,
            CleanCustomXml = ChkCleanCustomXml.IsChecked == true,
            RemoveComments = ChkRmComments.IsChecked == true,
            SelectedSheets = selectedSheets
        };
    }

    private async void BtnRunSingle_Click(object sender, RoutedEventArgs e)
    {
        if (_isBusy || string.IsNullOrEmpty(_currentFile)) return;
        var opts = BuildOptionsFromUi(includeSheetSelection: true);
        string outPath = ExcelCleaner.DefaultOutputPath(_currentFile);

        LblResultBanner.Visibility = Visibility.Collapsed;
        PbSingle.Value = 0;
        SetBusy(true, "Đang tối ưu hóa...");

        var res = await Task.Run(() => ExcelCleaner.Clean(
            _currentFile, outPath, opts,
            (pct, msg) => Dispatcher.Invoke(() => { PbSingle.Value = pct * 100.0; LblStatus.Text = msg; })));

        bool vi = _lang == LangId.VI;
        if (res.Success)
        {
            _lastOutputPath = res.OutputPath;
            LblResultBanner.Foreground = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#059669"));
            LblResultBanner.Text = vi
                ? $"★ {OoxmlUtils.FormatSize(res.OriginalSizeBytes)} → {OoxmlUtils.FormatSize(res.NewSizeBytes)} (giảm {res.ReductionPercent:F1}% trong {res.ElapsedSeconds:F2} giây)"
                : $"★ {OoxmlUtils.FormatSize(res.OriginalSizeBytes)} → {OoxmlUtils.FormatSize(res.NewSizeBytes)} (-{res.ReductionPercent:F1}% in {res.ElapsedSeconds:F2}s)";
            LblResultBanner.Visibility = Visibility.Visible;
            LblStatus.Text = vi ? $"Đã lưu: {res.OutputPath}" : res.OutputPath;
            TxtLog.Text = string.Join(Environment.NewLine, res.Logs) +
                          $"{Environment.NewLine}{Environment.NewLine}{(vi ? "File đầu ra:" : "Output:")}{Environment.NewLine}{res.OutputPath}";
            InfoTabs.SelectedIndex = 2;
        }
        else
        {
            LblResultBanner.Foreground = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#DC2626"));
            LblResultBanner.Text = res.ErrorMessage;
            LblResultBanner.Visibility = Visibility.Visible;
            TxtLog.Text = $"{(vi ? "LỖI" : "ERROR")}: {res.ErrorMessage}";
            MessageBox.Show(res.ErrorMessage, "Excel Doctor", MessageBoxButton.OK, MessageBoxImage.Error);
        }

        SetBusy(false);
    }

    private void BtnOpenFile_Click(object sender, RoutedEventArgs e)
    {
        if (string.IsNullOrEmpty(_lastOutputPath) || !File.Exists(_lastOutputPath)) return;
        Process.Start(new ProcessStartInfo(_lastOutputPath) { UseShellExecute = true });
    }

    private void BtnOpenFolder_Click(object sender, RoutedEventArgs e)
    {
        if (string.IsNullOrEmpty(_lastOutputPath) || !File.Exists(_lastOutputPath)) return;
        Process.Start("explorer.exe", $"/select,\"{Path.GetFullPath(_lastOutputPath)}\"");
    }

    // ------------------------------------------------------------------
    // BATCH MODE
    // ------------------------------------------------------------------
    private void RefreshBatchPreview()
    {
        if (_batchFiles.Count == 0) { TxtBatchLog.Text = I18n.Get(_lang).BatchEmpty; return; }
        bool vi = _lang == LangId.VI;
        var sb = new StringBuilder();
        sb.AppendLine(vi ? $"Đã thêm {_batchFiles.Count} file vào hàng đợi:" : $"Queued {_batchFiles.Count} files:");
        for (int i = 0; i < _batchFiles.Count; i++)
        {
            string sz = File.Exists(_batchFiles[i]) ? OoxmlUtils.FormatSize(new FileInfo(_batchFiles[i]).Length) : "?";
            sb.AppendLine($"  {i + 1}. {_batchFiles[i]} ({sz})");
        }
        TxtBatchLog.Text = sb.ToString();
    }

    private void BtnBatchAddFiles_Click(object sender, RoutedEventArgs e)
    {
        bool vi = _lang == LangId.VI;
        var dlg = new OpenFileDialog
        {
            Multiselect = true,
            Title = I18n.Get(_lang).BtnBatchFiles,
            Filter = vi
                ? "File Excel (*.xlsx;*.xlsm;*.xltx;*.xltm)|*.xlsx;*.xlsm;*.xltx;*.xltm"
                : "Excel Files (*.xlsx;*.xlsm;*.xltx;*.xltm)|*.xlsx;*.xlsm;*.xltx;*.xltm"
        };
        if (dlg.ShowDialog() == true)
        {
            foreach (var f in dlg.FileNames)
                if (!_batchFiles.Contains(f, StringComparer.OrdinalIgnoreCase)) _batchFiles.Add(f);
            RefreshBatchPreview();
        }
    }

    private void BtnBatchAddFolder_Click(object sender, RoutedEventArgs e)
    {
        string? folder = FolderPicker.ShowDialog(I18n.Get(_lang).BtnBatchFolder, new WindowInteropHelper(this).Handle);
        if (string.IsNullOrEmpty(folder)) return;
        foreach (var f in Directory.EnumerateFiles(folder).OrderBy(x => x))
        {
            if (IsSupportedExcel(f) &&
                !Path.GetFileNameWithoutExtension(f).EndsWith("_fixed", StringComparison.OrdinalIgnoreCase) &&
                !_batchFiles.Contains(f, StringComparer.OrdinalIgnoreCase))
            {
                _batchFiles.Add(f);
            }
        }
        RefreshBatchPreview();
    }

    private void BtnBatchClear_Click(object sender, RoutedEventArgs e)
    {
        if (_isBusy) return;
        _batchFiles.Clear();
        PbBatch.Value = 0;
        RefreshBatchPreview();
    }

    private async void BtnBatchRun_Click(object sender, RoutedEventArgs e)
    {
        if (_isBusy || _batchFiles.Count == 0) return;
        var opts = BuildOptionsFromUi(includeSheetSelection: false);
        var filesCopy = _batchFiles.ToList();

        bool vi = _lang == LangId.VI;
        SetBusy(true);
        PbBatch.Value = 0;
        TxtBatchLog.AppendText($"{Environment.NewLine}{(vi ? "=== BẮT ĐẦU XỬ LÝ HÀNG LOẠT ===" : "=== BATCH START ===")}{Environment.NewLine}");

        long totalOrig = 0, totalNew = 0;
        int okCount = 0, total = filesCopy.Count;

        await Task.Run(() =>
        {
            for (int i = 0; i < total; i++)
            {
                string f = filesCopy[i];
                var res = ExcelCleaner.Clean(f, ExcelCleaner.DefaultOutputPath(f), opts);
                string line;
                if (res.Success)
                {
                    okCount++; totalOrig += res.OriginalSizeBytes; totalNew += res.NewSizeBytes;
                    line = vi
                        ? $"[{i + 1}/{total}] THÀNH CÔNG: {Path.GetFileName(f)} | {OoxmlUtils.FormatSize(res.OriginalSizeBytes)} → {OoxmlUtils.FormatSize(res.NewSizeBytes)} (giảm {res.ReductionPercent:F1}%, {res.ElapsedSeconds:F2}s)"
                        : $"[{i + 1}/{total}] OK: {Path.GetFileName(f)} | {OoxmlUtils.FormatSize(res.OriginalSizeBytes)} → {OoxmlUtils.FormatSize(res.NewSizeBytes)} (-{res.ReductionPercent:F1}%, {res.ElapsedSeconds:F2}s)";
                }
                else line = $"[{i + 1}/{total}] {(vi ? "LỖI" : "ERR")}: {Path.GetFileName(f)} — {res.ErrorMessage}";

                double prog = (i + 1) * 100.0 / total;
                Dispatcher.Invoke(() => { TxtBatchLog.AppendText(line + Environment.NewLine); TxtBatchLog.ScrollToEnd(); PbBatch.Value = prog; });
            }
        });

        double pctAll = totalOrig > 0 ? (totalOrig - totalNew) * 100.0 / totalOrig : 0.0;
        TxtBatchLog.AppendText(vi
            ? $"=== HOÀN TẤT: {okCount}/{total} thành công | {OoxmlUtils.FormatSize(totalOrig)} → {OoxmlUtils.FormatSize(totalNew)} (giảm {pctAll:F1}%) ==={Environment.NewLine}"
            : $"=== DONE: {okCount}/{total} OK | {OoxmlUtils.FormatSize(totalOrig)} → {OoxmlUtils.FormatSize(totalNew)} (-{pctAll:F1}%) ==={Environment.NewLine}");
        TxtBatchLog.ScrollToEnd();
        SetBusy(false);
    }

    // ------------------------------------------------------------------
    // TAB 2: EXCEL UTILITIES (1 SINGLE SELECTED FILE -> INSTANT ACTION)
    // ------------------------------------------------------------------
    private async void BtnTool_Click(object sender, RoutedEventArgs e)
    {
        if (_isBusy || sender is not Button btn) return;
        int toolIdx = int.Parse(btn.Tag?.ToString() ?? "0");

        bool vi = _lang == LangId.VI;
        ToolResult? result = null;
        if (toolIdx == 5) // Merge multiple workbooks
        {
            var dlg = new OpenFileDialog
            {
                Multiselect = true,
                Title = I18n.Get(_lang).ToolTitles[5],
                Filter = vi ? "File Excel (*.xlsx;*.xlsm)|*.xlsx;*.xlsm" : "Excel Files (*.xlsx;*.xlsm)|*.xlsx;*.xlsm"
            };
            if (dlg.ShowDialog() != true) return;
            var inputs = new List<string>();
            if (!string.IsNullOrEmpty(_currentFile)) inputs.Add(_currentFile);
            foreach (var f in dlg.FileNames)
                if (!inputs.Contains(f, StringComparer.OrdinalIgnoreCase)) inputs.Add(f);
            if (inputs.Count < 2)
            {
                MessageBox.Show(vi ? "Cần ít nhất 2 file Excel khác nhau để gộp!" : "Please select at least 2 Excel files to merge!", "Excel Doctor", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }
            var sfd = new SaveFileDialog
            {
                Filter = vi ? "File Excel (*.xlsx)|*.xlsx" : "Excel Files (*.xlsx)|*.xlsx",
                FileName = "Excel_Merged.xlsx"
            };
            if (sfd.ShowDialog() != true) return;

            SetBusy(true);
            TxtToolLog.Text = vi ? "Đang xử lý, vui lòng chờ..." : "Processing...";
            result = await Task.Run(() => ExcelTools.MergeWorkbooks(inputs, sfd.FileName));
        }
        else
        {
            if (string.IsNullOrEmpty(_currentFile)) return;
            string dir = Path.GetDirectoryName(Path.GetFullPath(_currentFile)) ?? ".";
            string stem = Path.GetFileNameWithoutExtension(_currentFile);
            string ext = Path.GetExtension(_currentFile);
            string src = _currentFile;

            SetBusy(true);
            TxtToolLog.Text = vi ? "Đang xử lý, vui lòng chờ..." : "Processing...";
            result = await Task.Run(() => toolIdx switch
            {
                0 => ExcelTools.SplitWorkbookBySheets(src, Path.Combine(dir, stem + "_SplitSheets")),
                1 => ExcelTools.ExtractMediaAndEmbeddings(src, Path.Combine(dir, stem + "_Extracted")),
                2 => ExcelTools.UnhideAllSheets(src, Path.Combine(dir, stem + "_unhidden" + ext)),
                3 => ExcelTools.ConvertFormulasToValues(src, Path.Combine(dir, stem + "_values" + ext)),
                4 => ExcelTools.RemoveAllHyperlinks(src, Path.Combine(dir, stem + "_nohyperlinks" + ext)),
                _ => new ToolResult()
            });
        }

        if (result != null)
        {
            if (result.Success)
            {
                _lastToolOutput = result.OutputPath;
                TxtToolLog.Text = $"★ {result.Summary}{Environment.NewLine}{Environment.NewLine}" +
                                  string.Join(Environment.NewLine, result.Logs) +
                                  $"{Environment.NewLine}{Environment.NewLine}{(vi ? "Đầu ra:" : "Output:")}{Environment.NewLine}{result.OutputPath}";
            }
            else
            {
                TxtToolLog.Text = $"{(vi ? "LỖI" : "ERROR")}: {result.ErrorMessage}";
                MessageBox.Show(result.ErrorMessage, "Excel Doctor", MessageBoxButton.OK, MessageBoxImage.Warning);
            }
        }
        SetBusy(false);
    }

    private void BtnToolOpenOut_Click(object sender, RoutedEventArgs e)
    {
        if (string.IsNullOrEmpty(_lastToolOutput)) return;
        if (Directory.Exists(_lastToolOutput))
            Process.Start("explorer.exe", $"\"{Path.GetFullPath(_lastToolOutput)}\"");
        else if (File.Exists(_lastToolOutput))
            Process.Start("explorer.exe", $"/select,\"{Path.GetFullPath(_lastToolOutput)}\"");
    }
}
