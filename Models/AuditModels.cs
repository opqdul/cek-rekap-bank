using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Runtime.CompilerServices;

namespace CekRekapBank.Models;

public enum BankType
{
    Unknown,
    Mandiri,
    Bri,
    Bni,
    Bca
}

public enum IssueType
{
    SplitContinuationRow,
    BlankRowInTable,
    ShiftedRow,
    BalanceBreak
}

public class IssueItem : INotifyPropertyChanged
{
    private bool _isSelected;

    public string Id { get; init; } = Guid.NewGuid().ToString("N");
    public string SheetName { get; init; } = string.Empty;
    public int RowNumber { get; init; }
    public int? TargetRowNumber { get; init; }
    public List<int> RowsToDelete { get; init; } = new();
    public IssueType Type { get; init; }
    public bool CanAutoFix { get; init; }
    public string Description { get; init; } = string.Empty;
    public string BeforePreview { get; init; } = string.Empty;
    public string AfterPreview { get; init; } = string.Empty;

    // Structured payload used by ExcelFixer
    public string? MergedTextDesc { get; init; }
    public string? MergedTextBranch { get; init; }
    public string? MergedTextDate { get; init; }

    // Dynamic mapping for ShiftedRow: key = target canonical column, value = source column on this row
    public Dictionary<int, int>? DynamicSourceColMap { get; init; }
    // Track extra duplicate/stray columns to clear (e.g., BRI AQ duplicate balance)
    public int ShiftedMaxColToClear { get; init; }

    public bool IsSelected
    {
        get => _isSelected;
        set
        {
            bool next = CanAutoFix && value;
            if (_isSelected != next)
            {
                _isSelected = next;
                OnPropertyChanged();
            }
        }
    }

    public string TypeLabel => Type switch
    {
        IssueType.SplitContinuationRow => "Baris Terpotong",
        IssueType.BlankRowInTable => "Baris Kosong",
        IssueType.ShiftedRow => "Kolom Bergeser",
        IssueType.BalanceBreak => "Selisih Saldo",
        _ => "Lainnya"
    };

    public string StatusLabel => CanAutoFix ? "Otomatis" : "Cek Manual";

    public string RowDisplay => TargetRowNumber.HasValue && Type == IssueType.SplitContinuationRow
        ? $"{TargetRowNumber.Value} + {RowNumber}"
        : RowNumber.ToString();

    public event PropertyChangedEventHandler? PropertyChanged;

    protected void OnPropertyChanged([CallerMemberName] string? propertyName = null)
        => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(propertyName));
}

public class SheetAuditResult
{
    public string SheetName { get; init; } = string.Empty;
    public BankType BankType { get; init; }
    public int HeaderRow { get; init; }
    public int DataStartRow { get; init; }
    public int DataEndRow { get; init; }
    public int? SaldoAkhirRow { get; init; }
    public int TransactionRowCount { get; init; }

    public ObservableCollection<IssueItem> Issues { get; } = new();

    public string BankLabel => BankType switch
    {
        BankType.Mandiri => "Mandiri",
        BankType.Bri => "BRI",
        BankType.Bni => "BNI",
        BankType.Bca => "BCA",
        _ => "Umum"
    };

    public int TotalIssueCount => Issues.Count;
    public int AutoFixCount => Issues.Count(i => i.CanAutoFix);
    public int ManualCheckCount => Issues.Count(i => !i.CanAutoFix);
    public int SelectedFixCount => Issues.Count(i => i.CanAutoFix && i.IsSelected);
    public bool HasIssues => Issues.Count > 0;
    public bool HasManualIssues => ManualCheckCount > 0;

    public string BadgeText => TotalIssueCount == 0
        ? "Aman"
        : TotalIssueCount.ToString();
}

public class WorkbookAuditResult
{
    public string FilePath { get; init; } = string.Empty;
    public string FileName { get; init; } = string.Empty;
    public List<SheetAuditResult> Sheets { get; init; } = new();

    public int TotalIssues => Sheets.Sum(s => s.TotalIssueCount);
    public int TotalAutoFixable => Sheets.Sum(s => s.AutoFixCount);
    public int TotalManualChecks => Sheets.Sum(s => s.ManualCheckCount);
    public int TotalSelectedFixes => Sheets.Sum(s => s.SelectedFixCount);
    public int SheetsWithIssues => Sheets.Count(s => s.HasIssues);
}

public class FixOptions
{
    public bool UnmergeForSort { get; set; } = true;
}

public class FixExecutionReport
{
    public string SourceFilePath { get; init; } = string.Empty;
    public string OutputFilePath { get; init; } = string.Empty;
    public int SplitRowsMerged { get; set; }
    public int BlankRowsDeleted { get; set; }
    public int ShiftedRowsFixed { get; set; }
    public int SheetsPreparedForSort { get; set; }
    public int RemainingManualWarnings { get; set; }
    public List<string> Details { get; } = new();

    public int TotalFixed => SplitRowsMerged + BlankRowsDeleted + ShiftedRowsFixed;
}
