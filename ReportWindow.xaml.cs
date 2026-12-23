using System.Diagnostics;
using System.Windows;
using CekRekapBank.Models;
using CekRekapBank.Services;

namespace CekRekapBank;

public partial class ReportWindow : Window
{
    private readonly FixExecutionReport _report;

    public ReportWindow(FixExecutionReport report)
    {
        InitializeComponent();
        Title = $"Hasil Perbaikan - Cek Rekap Bank {UpdateChecker.CurrentVersionDisplay}";
        _report = report;

        OutputPathText.Text = report.OutputFilePath;

        var lines = new List<string>
        {
            $"Total perbaikan data: {report.TotalFixed}",
            $"- Baris terpotong digabung: {report.SplitRowsMerged}",
            $"- Baris kosong dihapus: {report.BlankRowsDeleted}",
            $"- Baris kolom bergeser diluruskan: {report.ShiftedRowsFixed}"
        };
        if (report.SheetsPreparedForSort > 0)
            lines.Add($"- Sheet dirapikan agar bisa Sort/Filter: {report.SheetsPreparedForSort} sheet");

        CountsSummaryText.Text = string.Join("\n", lines);

        if (report.RemainingManualWarnings > 0)
        {
            ManualWarningText.Visibility = Visibility.Visible;
            ManualWarningText.Text = $"Catatan: Masih ada {report.RemainingManualWarnings} peringatan selisih saldo untuk dicek manual ke mutasi bank.";
        }

        DetailsTextBox.Text = report.Details.Count > 0
            ? string.Join(Environment.NewLine, report.Details)
            : "Tidak ada perubahan.";
    }

    private void OpenExcelButton_Click(object sender, RoutedEventArgs e)
    {
        try
        {
            Process.Start(new ProcessStartInfo(_report.OutputFilePath) { UseShellExecute = true });
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, $"Tidak dapat membuka file di Excel:\n{ex.Message}", "Gagal Membuka",
                MessageBoxButton.OK, MessageBoxImage.Warning);
        }
    }

    private void OpenFolderButton_Click(object sender, RoutedEventArgs e)
    {
        try
        {
            Process.Start(new ProcessStartInfo("explorer.exe", $"/select,\"{_report.OutputFilePath}\"")
            {
                UseShellExecute = true
            });
        }
        catch (Exception ex)
        {
            MessageBox.Show(this, $"Tidak dapat membuka folder:\n{ex.Message}", "Gagal Membuka",
                MessageBoxButton.OK, MessageBoxImage.Warning);
        }
    }

    private void CloseButton_Click(object sender, RoutedEventArgs e)
    {
        Close();
    }
}
