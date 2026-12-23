using System.IO;
using System.Text;
using System.Windows;
using CekRekapBank.Services;

namespace CekRekapBank;

public partial class App : Application
{
    private void Application_Startup(object sender, StartupEventArgs e)
    {
        if (e.Args.Length >= 3 && e.Args[0].Equals("--selftest", StringComparison.OrdinalIgnoreCase))
        {
            int exitCode = RunSelfTest(e.Args[1], e.Args[2]);
            Shutdown(exitCode);
            return;
        }

        DispatcherUnhandledException += (_, args) =>
        {
            MessageBox.Show(
                $"Terjadi kesalahan tak terduga pada aplikasi:\n\n{args.Exception.Message}",
                $"Kesalahan Aplikasi - Cek Rekap Bank {UpdateChecker.CurrentVersionDisplay}",
                MessageBoxButton.OK,
                MessageBoxImage.Error);
            args.Handled = true;
        };

        string? initialFile = (e.Args.Length == 1 && File.Exists(e.Args[0])) ? e.Args[0] : null;
        var mainWindow = new MainWindow(initialFile);
        MainWindow = mainWindow;
        mainWindow.Show();
    }

    private static int RunSelfTest(string inputDir, string outputDir)
    {
        Directory.CreateDirectory(outputDir);
        string logPath = Path.Combine(outputDir, "selftest_report.txt");
        var sb = new StringBuilder();

        try
        {
            var files = Directory.GetFiles(inputDir, "*.xlsx")
                .Where(f => !Path.GetFileName(f).StartsWith("~$", StringComparison.Ordinal) &&
                            !f.EndsWith("_RAPI.xlsx", StringComparison.OrdinalIgnoreCase))
                .OrderBy(f => f)
                .ToList();
            sb.AppendLine($"Cek Rekap Bank {UpdateChecker.CurrentVersionDisplay} - Self Test ({files.Count} file)");
            sb.AppendLine(new string('=', 80));

            foreach (var file in files)
            {
                string fn = Path.GetFileName(file);
                sb.AppendLine();
                sb.AppendLine($"FILE: {fn}");

                var audit = ExcelAnalyzer.AnalyzeFile(file);
                sb.AppendLine($"  Sheet: {audit.Sheets.Count} | Total Temuan: {audit.TotalIssues} | Otomatis: {audit.TotalAutoFixable} | Cek Manual: {audit.TotalManualChecks}");
                foreach (var sh in audit.Sheets.Where(s => s.HasIssues))
                {
                    var grouped = sh.Issues.GroupBy(i => i.TypeLabel)
                        .Select(g => $"{g.Key}={g.Count()}");
                    sb.AppendLine($"    - [{sh.SheetName}] ({sh.BankLabel}): {string.Join(", ", grouped)}");
                    foreach (var m in sh.Issues.Where(i => !i.CanAutoFix))
                    {
                        sb.AppendLine($"        [MANUAL] Baris {m.RowNumber}: {m.Description}");
                    }
                }

                string outName = Path.GetFileNameWithoutExtension(file) + "_RAPI.xlsx";
                string outPath = Path.Combine(outputDir, outName);

                var report = ExcelFixer.ApplyFixes(audit, new CekRekapBank.Models.FixOptions { UnmergeForSort = true }, outPath);
                sb.AppendLine($"  PERBAIKAN: Total={report.TotalFixed} (Terpotong={report.SplitRowsMerged}, Kosong={report.BlankRowsDeleted}, Bergeser={report.ShiftedRowsFixed}, SortReady={report.SheetsPreparedForSort})");

                var reAudit = ExcelAnalyzer.AnalyzeFile(outPath);
                sb.AppendLine($"  CEK ULANG HASIL: Total Temuan={reAudit.TotalIssues} | Otomatis={reAudit.TotalAutoFixable} | Cek Manual={reAudit.TotalManualChecks}");
                foreach (var sh in reAudit.Sheets.Where(s => s.HasIssues))
                {
                    foreach (var iss in sh.Issues)
                    {
                        sb.AppendLine($"    [SISA] [{sh.SheetName}] Baris {iss.RowDisplay} ({iss.TypeLabel} / {iss.StatusLabel}): {iss.Description}");
                    }
                }
            }

            File.WriteAllText(logPath, sb.ToString(), Encoding.UTF8);
            return 0;
        }
        catch (Exception ex)
        {
            sb.AppendLine("ERROR: " + ex);
            File.WriteAllText(logPath, sb.ToString(), Encoding.UTF8);
            return 1;
        }
    }
}
