using System;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows;
using ExcelDoctor.Core;

namespace ExcelDoctor;

public partial class App : Application
{
    [DllImport("shell32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern int SetCurrentProcessExplicitAppUserModelID(string appId);

    protected override void OnStartup(StartupEventArgs e)
    {
        AppDomain.CurrentDomain.UnhandledException += (_, ex) =>
        {
            try
            {
                string log = Path.Combine(Path.GetTempPath(), "ExcelDoctor_crash.log");
                File.WriteAllText(log, ex.ExceptionObject?.ToString() ?? "Unknown error");
            }
            catch { }
        };
        DispatcherUnhandledException += (_, ex) =>
        {
            try
            {
                string log = Path.Combine(Path.GetTempPath(), "ExcelDoctor_crash.log");
                File.WriteAllText(log, ex.Exception.ToString());
                MessageBox.Show($"Lỗi không mong muốn:\n{ex.Exception.Message}\n\nChi tiết đã lưu tại: {log}",
                    "Excel Doctor", MessageBoxButton.OK, MessageBoxImage.Error);
            }
            catch { }
            ex.Handled = true;
        };

        try { SetCurrentProcessExplicitAppUserModelID("ExcelDoctor.WPF.4.0"); } catch { }

        if (e.Args.Length >= 2 && e.Args[0].Equals("--cli-clean", StringComparison.OrdinalIgnoreCase))
        {
            string input = e.Args[1];
            string output = e.Args.Length >= 3 && !e.Args[2].StartsWith("--")
                ? e.Args[2]
                : ExcelCleaner.DefaultOutputPath(input);
            var flags = e.Args.Select(a => a.ToLowerInvariant()).ToHashSet();
            var opts = flags.Contains("--max") ? CleanOptions.FromPreset(SmartPreset.MaxShrink)
                     : flags.Contains("--safe") ? CleanOptions.FromPreset(SmartPreset.Safe)
                     : flags.Contains("--dataonly") ? CleanOptions.FromPreset(SmartPreset.DataOnly)
                     : CleanOptions.FromPreset(SmartPreset.Balanced);
            if (flags.Contains("--remove-ole")) opts.RemoveOleEmbeddings = true;
            var res = ExcelCleaner.Clean(input, output, opts);
            File.WriteAllText(output + ".log.txt",
                $"SUCCESS={res.Success}\nORIG={res.OriginalSizeBytes}\nNEW={res.NewSizeBytes}\n" +
                $"PCT={res.ReductionPercent:F2}\nTIME={res.ElapsedSeconds:F3}\nERR={res.ErrorMessage}\n" +
                string.Join("\n", res.Logs));
            Shutdown(res.Success ? 0 : 1);
            return;
        }
        if (e.Args.Length >= 3 && e.Args[0].Equals("--cli-split", StringComparison.OrdinalIgnoreCase))
        {
            Shutdown(ExcelTools.SplitWorkbookBySheets(e.Args[1], e.Args[2]).Success ? 0 : 1);
            return;
        }
        if (e.Args.Length >= 4 && e.Args[0].Equals("--cli-merge", StringComparison.OrdinalIgnoreCase))
        {
            Shutdown(ExcelTools.MergeWorkbooks(e.Args.Skip(2).ToList(), e.Args[1]).Success ? 0 : 1);
            return;
        }
        if (e.Args.Length >= 3 && e.Args[0].Equals("--cli-extract", StringComparison.OrdinalIgnoreCase))
        {
            Shutdown(ExcelTools.ExtractMediaAndEmbeddings(e.Args[1], e.Args[2]).Success ? 0 : 1);
            return;
        }
        if (e.Args.Length >= 3 && e.Args[0].Equals("--cli-unhide", StringComparison.OrdinalIgnoreCase))
        {
            Shutdown(ExcelTools.UnhideAllSheets(e.Args[1], e.Args[2]).Success ? 0 : 1);
            return;
        }
        if (e.Args.Length >= 3 && e.Args[0].Equals("--cli-values", StringComparison.OrdinalIgnoreCase))
        {
            Shutdown(ExcelTools.ConvertFormulasToValues(e.Args[1], e.Args[2]).Success ? 0 : 1);
            return;
        }
        if (e.Args.Length >= 3 && e.Args[0].Equals("--cli-nohl", StringComparison.OrdinalIgnoreCase))
        {
            Shutdown(ExcelTools.RemoveAllHyperlinks(e.Args[1], e.Args[2]).Success ? 0 : 1);
            return;
        }

        base.OnStartup(e);
        string? initialFile = e.Args.FirstOrDefault(a => !a.StartsWith("--") && File.Exists(a));
        int initialTab = 0;
        var tabArg = e.Args.FirstOrDefault(a => a.StartsWith("--tab=", StringComparison.OrdinalIgnoreCase));
        if (tabArg != null && int.TryParse(tabArg.Substring(6), out int parsedTab)) initialTab = parsedTab;

        var win = new MainWindow(initialFile, initialTab);
        MainWindow = win;
        win.Show();
    }
}
