using System.Diagnostics;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using CekRekapBank.Models;
using CekRekapBank.Services;
using Microsoft.Win32;

namespace CekRekapBank;

public sealed class SheetNavItem
{
    public bool IsAllSheets { get; init; }
    public SheetAuditResult? Sheet { get; init; }
    public string Title { get; init; } = string.Empty;
    public string BankLabel { get; init; } = string.Empty;
    public string BadgeText { get; init; } = string.Empty;
    public Brush BadgeColor { get; init; } = SystemColors.ControlTextBrush;
}

public partial class MainWindow : Window
{
    private WorkbookAuditResult? _currentAudit;
    private readonly string? _initialFile;
    private bool _isBusy;
    private bool _isInitialized;
    private bool _isCheckingUpdate;
    private UpdateCheckResult? _availableUpdate;

    private static readonly Brush OkBrush = new SolidColorBrush(Color.FromRgb(0x00, 0x64, 0x00));
    private static readonly Brush WarnBrush = new SolidColorBrush(Color.FromRgb(0x9A, 0x4E, 0x00));
    private static readonly Brush ManualBrush = new SolidColorBrush(Color.FromRgb(0xB0, 0x00, 0x00));

    public MainWindow(string? initialFile = null)
    {
        InitializeComponent();
        Title = $"Cek Rekap Bank {UpdateChecker.CurrentVersionDisplay}";
        _initialFile = initialFile;

        IssueTypeFilterCombo.ItemsSource = new[]
        {
            "Semua",
            "Baris Terpotong",
            "Baris Kosong",
            "Kolom Bergeser",
            "Selisih Saldo"
        };
        IssueTypeFilterCombo.SelectedIndex = 0;

        _isInitialized = true;
        UpdateActionBarState();

        Loaded += async (_, _) =>
        {
            _ = CheckForUpdatesAsync(isManual: false);
            if (!string.IsNullOrEmpty(_initialFile) && File.Exists(_initialFile))
            {
                await LoadExcelFileAsync(_initialFile);
            }
        };
    }

    private void Window_DragOver(object sender, DragEventArgs e)
    {
        if (e.Data.GetDataPresent(DataFormats.FileDrop))
        {
            var files = (string[])e.Data.GetData(DataFormats.FileDrop);
            if (files.Length > 0 && files[0].EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase))
            {
                e.Effects = DragDropEffects.Copy;
                e.Handled = true;
                return;
            }
        }
        e.Effects = DragDropEffects.None;
        e.Handled = true;
    }

    private async void Window_Drop(object sender, DragEventArgs e)
    {
        if (_isBusy) return;
        if (e.Data.GetDataPresent(DataFormats.FileDrop))
        {
            var files = (string[])e.Data.GetData(DataFormats.FileDrop);
            if (files.Length > 0 && files[0].EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase))
            {
                await LoadExcelFileAsync(files[0]);
            }
            else
            {
                MessageBox.Show(this, "Hanya file Excel berformat .xlsx yang didukung.", "Format Tidak Didukung",
                    MessageBoxButton.OK, MessageBoxImage.Warning);
            }
        }
    }

    private async void OpenFileButton_Click(object sender, RoutedEventArgs e)
    {
        if (_isBusy) return;

        var dlg = new OpenFileDialog
        {
            Title = "Pilih File Rekap Bank (.xlsx)",
            Filter = "File Excel (*.xlsx)|*.xlsx",
            CheckFileExists = true
        };

        if (dlg.ShowDialog(this) == true)
        {
            await LoadExcelFileAsync(dlg.FileName);
        }
    }

    private async void ReloadButton_Click(object sender, RoutedEventArgs e)
    {
        if (_isBusy || _currentAudit == null) return;
        await LoadExcelFileAsync(_currentAudit.FilePath);
    }

    private async Task LoadExcelFileAsync(string path)
    {
        SetBusy(true, $"Memeriksa file: {Path.GetFileName(path)}...");
        try
        {
            var audit = await Task.Run(() => ExcelAnalyzer.AnalyzeFile(path));
            _currentAudit = audit;

            FilePathTextBox.Text = path;
            OnlyProblemSheetsCheck.IsEnabled = true;

            RebuildSheetList();
            UpdateActionBarState();

            string statusMsg = audit.TotalIssues == 0
                ? $"Selesai memeriksa {audit.FileName}. Tidak ditemukan masalah."
                : $"Selesai memeriksa {audit.FileName}. Ditemukan {audit.TotalIssues} temuan pada {audit.SheetsWithIssues} sheet.";
            StatusText.Text = statusMsg;
        }
        catch (Exception ex)
        {
            MessageBox.Show(this,
                $"Gagal membaca file Excel:\n{ex.Message}",
                "Gagal Membuka File",
                MessageBoxButton.OK,
                MessageBoxImage.Error);
            StatusText.Text = "Gagal memeriksa file.";
        }
        finally
        {
            SetBusy(false, StatusText.Text);
        }
    }

    private void RebuildSheetList()
    {
        if (_currentAudit == null) return;

        bool onlyProblems = OnlyProblemSheetsCheck.IsChecked == true;
        var navItems = new List<SheetNavItem>
        {
            new()
            {
                IsAllSheets = true,
                Title = "(Semua Sheet)",
                BankLabel = $"{_currentAudit.Sheets.Count} sheet",
                BadgeText = _currentAudit.TotalIssues == 0 ? "Aman" : _currentAudit.TotalIssues.ToString(),
                BadgeColor = _currentAudit.TotalManualChecks > 0 ? ManualBrush
                    : (_currentAudit.TotalIssues > 0 ? WarnBrush : OkBrush)
            }
        };

        foreach (var sh in _currentAudit.Sheets)
        {
            if (onlyProblems && !sh.HasIssues) continue;
            navItems.Add(new SheetNavItem
            {
                IsAllSheets = false,
                Sheet = sh,
                Title = sh.SheetName,
                BankLabel = sh.BankLabel,
                BadgeText = sh.BadgeText,
                BadgeColor = sh.HasManualIssues ? ManualBrush : (sh.HasIssues ? WarnBrush : OkBrush)
            });
        }

        SheetListView.ItemsSource = navItems;
        SheetListView.SelectedIndex = 0;
    }

    private void OnlyProblemSheetsCheck_Changed(object sender, RoutedEventArgs e)
    {
        if (!_isInitialized) return;
        RebuildSheetList();
    }

    private void SheetListView_SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (!_isInitialized) return;
        RefreshIssuesGrid();
    }

    private void IssueTypeFilterCombo_SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (!_isInitialized) return;
        RefreshIssuesGrid();
    }

    private IEnumerable<IssueItem> GetVisibleIssues()
    {
        if (_currentAudit == null || SheetListView.SelectedItem is not SheetNavItem nav)
            return Enumerable.Empty<IssueItem>();

        IEnumerable<IssueItem> items = nav.IsAllSheets
            ? _currentAudit.Sheets.SelectMany(s => s.Issues)
            : (nav.Sheet?.Issues ?? Enumerable.Empty<IssueItem>());

        string filter = IssueTypeFilterCombo.SelectedItem as string ?? "Semua";
        if (filter != "Semua")
        {
            items = items.Where(i => i.TypeLabel == filter);
        }

        return items;
    }

    private void RefreshIssuesGrid()
    {
        if (!_isInitialized || IssuesDataGrid == null)
            return;

        if (_currentAudit == null || SheetListView.SelectedItem is not SheetNavItem nav)
        {
            IssuesDataGrid.ItemsSource = null;
            return;
        }

        SheetNameColumn.Visibility = nav.IsAllSheets ? Visibility.Visible : Visibility.Collapsed;
        SelectedSheetHeaderText.Text = nav.IsAllSheets
            ? $"Semua Sheet ({_currentAudit.TotalIssues} temuan)"
            : $"{nav.Sheet!.SheetName} ({nav.Sheet.BankLabel}, {nav.Sheet.TransactionRowCount} transaksi)";

        var list = GetVisibleIssues().ToList();
        IssuesDataGrid.ItemsSource = list;

        if (list.Count == 0)
        {
            DetailBeforeText.Text = "-";
            DetailAfterText.Text = "-";
        }
        else
        {
            IssuesDataGrid.SelectedIndex = 0;
        }
    }

    private void IssuesDataGrid_SelectionChanged(object sender, SelectionChangedEventArgs e)
    {
        if (!_isInitialized || DetailBeforeText == null || DetailAfterText == null)
            return;

        if (IssuesDataGrid.SelectedItem is IssueItem item)
        {
            DetailBeforeText.Text = item.BeforePreview;
            DetailAfterText.Text = item.AfterPreview;
        }
        else
        {
            DetailBeforeText.Text = "-";
            DetailAfterText.Text = "-";
        }
    }

    private void IssueCheckBox_Click(object sender, RoutedEventArgs e)
    {
        if (!_isInitialized) return;
        UpdateActionBarState();
    }

    private void CheckAllButton_Click(object sender, RoutedEventArgs e)
    {
        foreach (var item in GetVisibleIssues().Where(i => i.CanAutoFix))
            item.IsSelected = true;
        UpdateActionBarState();
    }

    private void UncheckAllButton_Click(object sender, RoutedEventArgs e)
    {
        foreach (var item in GetVisibleIssues().Where(i => i.CanAutoFix))
            item.IsSelected = false;
        UpdateActionBarState();
    }

    private void UnmergeForSortCheck_Changed(object sender, RoutedEventArgs e)
    {
        if (!_isInitialized) return;
        UpdateActionBarState();
    }

    private void UpdateActionBarState()
    {
        if (!_isInitialized || SummaryText == null || FixAndSaveButton == null)
            return;

        if (_currentAudit == null)
        {
            SummaryText.Text = "Belum ada file diperiksa.";
            FixAndSaveButton.IsEnabled = false;
            return;
        }

        int selectedCount = _currentAudit.TotalSelectedFixes;
        bool unmergeChecked = UnmergeForSortCheck.IsChecked == true;
        SummaryText.Text =
            $"Sheet: {_currentAudit.Sheets.Count}  |  Temuan: {_currentAudit.TotalIssues}  |  Otomatis: {_currentAudit.TotalAutoFixable}  |  Cek Manual: {_currentAudit.TotalManualChecks}  |  Dipilih: {selectedCount}";
        FixAndSaveButton.IsEnabled = !_isBusy && (selectedCount > 0 || unmergeChecked);
    }

    private async void FixAndSaveButton_Click(object sender, RoutedEventArgs e)
    {
        if (_isBusy || _currentAudit == null) return;

        string dir = Path.GetDirectoryName(_currentAudit.FilePath) ?? Environment.GetFolderPath(Environment.SpecialFolder.Desktop);
        string baseName = Path.GetFileNameWithoutExtension(_currentAudit.FilePath);
        string defaultName = $"{baseName}_RAPI.xlsx";

        var dlg = new SaveFileDialog
        {
            Title = "Simpan File Excel Hasil Perbaikan",
            Filter = "File Excel (*.xlsx)|*.xlsx",
            InitialDirectory = dir,
            FileName = defaultName,
            OverwritePrompt = true
        };

        if (dlg.ShowDialog(this) != true)
            return;

        if (string.Equals(Path.GetFullPath(dlg.FileName), Path.GetFullPath(_currentAudit.FilePath), StringComparison.OrdinalIgnoreCase))
        {
            MessageBox.Show(this,
                "Simpan ke nama file baru agar file asli tetap aman sebagai cadangan.",
                "Gunakan Nama File Baru",
                MessageBoxButton.OK,
                MessageBoxImage.Warning);
            return;
        }

        var auditRef = _currentAudit;
        var options = new FixOptions
        {
            UnmergeForSort = UnmergeForSortCheck.IsChecked == true
        };
        string outPath = dlg.FileName;

        SetBusy(true, "Menyimpan file Excel hasil perbaikan...");
        try
        {
            var report = await Task.Run(() => ExcelFixer.ApplyFixes(auditRef, options, outPath));
            StatusText.Text = $"Tersimpan: {Path.GetFileName(outPath)}";

            var reportWindow = new ReportWindow(report) { Owner = this };
            reportWindow.ShowDialog();
        }
        catch (Exception ex)
        {
            MessageBox.Show(this,
                $"Gagal menyimpan hasil perbaikan:\n{ex.Message}",
                "Gagal Menyimpan",
                MessageBoxButton.OK,
                MessageBoxImage.Error);
            StatusText.Text = "Gagal menyimpan file.";
        }
        finally
        {
            SetBusy(false, StatusText.Text);
        }
    }

    private void SetBusy(bool busy, string message)
    {
        _isBusy = busy;
        StatusText.Text = message;
        LoadingProgressItem.Visibility = busy ? Visibility.Visible : Visibility.Collapsed;
        OpenFileButton.IsEnabled = !busy;
        ReloadButton.IsEnabled = !busy && _currentAudit != null;
        CheckAllButton.IsEnabled = !busy && _currentAudit != null;
        UncheckAllButton.IsEnabled = !busy && _currentAudit != null;
        OnlyProblemSheetsCheck.IsEnabled = !busy && _currentAudit != null;
        UnmergeForSortCheck.IsEnabled = !busy;
        // Cursor intentionally stays normal arrow (no loading spinner cursor)
        UpdateActionBarState();
    }

    private async void UpdateCheckLink_Click(object sender, RoutedEventArgs e)
    {
        if (_availableUpdate != null && _availableUpdate.UpdateAvailable)
        {
            PromptOpenUpdate(_availableUpdate);
            return;
        }
        await CheckForUpdatesAsync(isManual: true);
    }

    private async Task CheckForUpdatesAsync(bool isManual)
    {
        if (_isCheckingUpdate) return;
        _isCheckingUpdate = true;
        if (isManual)
        {
            UpdateLinkRun.Text = "Memeriksa update...";
        }

        try
        {
            var result = await UpdateChecker.CheckLatestReleaseAsync();
            if (!IsLoaded) return;

            if (result.Success && result.UpdateAvailable)
            {
                _availableUpdate = result;
                UpdateLinkRun.Text = $"Update tersedia: {result.LatestVersion}";
                UpdateLinkRun.Foreground = OkBrush;
                UpdateLinkRun.FontWeight = FontWeights.SemiBold;
                PromptOpenUpdate(result);
            }
            else if (result.Success)
            {
                UpdateLinkRun.Text = "Cek Update";
                if (isManual)
                {
                    MessageBox.Show(this,
                        $"Cek Rekap Bank sudah menggunakan versi terbaru ({result.CurrentVersion}).",
                        "Tidak Ada Pembaruan",
                        MessageBoxButton.OK,
                        MessageBoxImage.Information);
                }
            }
            else
            {
                UpdateLinkRun.Text = "Cek Update";
                if (isManual)
                {
                    MessageBox.Show(this,
                        $"Gagal memeriksa pembaruan. Pastikan komputer terhubung ke internet.\n\nDetail: {result.ErrorMessage}",
                        "Gagal Cek Update",
                        MessageBoxButton.OK,
                        MessageBoxImage.Warning);
                }
            }
        }
        finally
        {
            _isCheckingUpdate = false;
        }
    }

    private void PromptOpenUpdate(UpdateCheckResult update)
    {
        string notesBlock = string.Empty;
        if (!string.IsNullOrWhiteSpace(update.ReleaseNotes))
        {
            string trimmed = update.ReleaseNotes.Length > 350
                ? update.ReleaseNotes[..350] + "..."
                : update.ReleaseNotes;
            notesBlock = $"\n\nCatatan rilis:\n{trimmed}";
        }

        var answer = MessageBox.Show(this,
            $"Tersedia versi baru Cek Rekap Bank {update.LatestVersion} (versi saat ini {update.CurrentVersion}).{notesBlock}\n\nBuka halaman unduhan sekarang?",
            "Pembaruan Tersedia",
            MessageBoxButton.YesNo,
            MessageBoxImage.Information);

        if (answer == MessageBoxResult.Yes)
        {
            try
            {
                Process.Start(new ProcessStartInfo(update.ReleasePageUrl) { UseShellExecute = true });
            }
            catch (Exception ex)
            {
                MessageBox.Show(this,
                    $"Tidak dapat membuka browser:\n{ex.Message}",
                    "Gagal Membuka Tautan",
                    MessageBoxButton.OK,
                    MessageBoxImage.Warning);
            }
        }
    }
}
