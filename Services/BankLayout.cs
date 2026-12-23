using CekRekapBank.Models;
using ClosedXML.Excel;

namespace CekRekapBank.Services;

public sealed record MergeSpan(int StartCol, int EndCol);

public sealed class BankLayoutInfo
{
    public BankType BankType { get; init; }
    public int DateCol { get; init; }
    public int DescCol { get; init; }
    public int? BranchCol { get; init; }
    public int? RefOrTellerOrJournalCol { get; init; }
    public int? DebitCol { get; init; }
    public int? CreditCol { get; init; }
    public int? SingleAmountCol { get; init; }
    public int? DbCrCol { get; init; }
    public int BalanceCol { get; init; }
    public int ColorStartCol { get; init; }
    public int ColorEndCol { get; init; }
    public int MaxTableCol { get; init; }
    public MergeSpan[] RowMerges { get; init; } = Array.Empty<MergeSpan>();

    public string BalanceColLetter => XLHelper.GetColumnLetterFromNumber(BalanceCol);
}

public static class BankLayout
{
    public static readonly BankLayoutInfo Mandiri = new()
    {
        BankType = BankType.Mandiri,
        DateCol = 1,       // A
        DescCol = 4,       // D
        RefOrTellerOrJournalCol = 7, // G
        DebitCol = 9,      // I
        CreditCol = 11,    // K
        BalanceCol = 15,   // O
        ColorStartCol = 1, // A
        ColorEndCol = 16,  // P
        MaxTableCol = 18,  // R
        RowMerges = new[]
        {
            new MergeSpan(1, 3),   // A:C
            new MergeSpan(4, 6),   // D:F
            new MergeSpan(7, 8),   // G:H
            new MergeSpan(9, 10),  // I:J
            new MergeSpan(11, 14), // K:N
            new MergeSpan(15, 16)  // O:P
        }
    };

    public static readonly BankLayoutInfo Bri = new()
    {
        BankType = BankType.Bri,
        DateCol = 1,       // A
        DescCol = 5,       // E
        RefOrTellerOrJournalCol = 17, // Q
        DebitCol = 21,     // U
        CreditCol = 30,    // AD
        BalanceCol = 37,   // AK
        ColorStartCol = 1, // A
        ColorEndCol = 43,  // AQ
        MaxTableCol = 49,  // AW (covers shifted AQ:AW)
        RowMerges = new[]
        {
            new MergeSpan(1, 4),   // A:D
            new MergeSpan(5, 16),  // E:P
            new MergeSpan(17, 20), // Q:T
            new MergeSpan(21, 29), // U:AC
            new MergeSpan(30, 36), // AD:AJ
            new MergeSpan(37, 43)  // AK:AQ
        }
    };

    public static readonly BankLayoutInfo Bni = new()
    {
        BankType = BankType.Bni,
        DateCol = 1,       // A
        BranchCol = 2,     // B
        RefOrTellerOrJournalCol = 5, // E
        DescCol = 6,       // F
        SingleAmountCol = 15, // O
        DbCrCol = 17,      // Q
        BalanceCol = 18,   // R
        ColorStartCol = 1, // A
        ColorEndCol = 22,  // V
        MaxTableCol = 24,  // X
        RowMerges = new[]
        {
            new MergeSpan(2, 4),   // B:D
            new MergeSpan(6, 14),  // F:N
            new MergeSpan(15, 16), // O:P
            new MergeSpan(18, 22)  // R:V
        }
    };

    public static readonly BankLayoutInfo Bca = new()
    {
        BankType = BankType.Bca,
        DateCol = 1,       // A
        DescCol = 2,       // B
        BranchCol = 3,     // C
        SingleAmountCol = 4, // D
        BalanceCol = 5,    // E
        ColorStartCol = 1, // A
        ColorEndCol = 5,   // E
        MaxTableCol = 7,   // G
        RowMerges = Array.Empty<MergeSpan>()
    };

    public static BankType DetectBankType(IXLWorksheet ws)
    {
        string name = ws.Name.Trim().ToUpperInvariant();
        if (name.Contains("MANDIRI")) return BankType.Mandiri;
        if (name.Contains("BRI")) return BankType.Bri;
        if (name.Contains("BNI")) return BankType.Bni;
        if (name.Contains("BCA")) return BankType.Bca;

        // Fallback: inspect top 10 rows
        for (int r = 1; r <= 10; r++)
        {
            string rowText = string.Join(" ",
                Enumerable.Range(1, 20)
                    .Select(c => ws.Cell(r, c).GetFormattedString())
                    .Where(s => !string.IsNullOrWhiteSpace(s)));
            string up = rowText.ToUpperInvariant();
            if (up.Contains("BNI TRANSACTION")) return BankType.Bni;
            if (up.Contains("POSTING DATE") && up.Contains("REMARK")) return BankType.Mandiri;
            if (up.Contains("URAIAN TRANSAKSI")) return BankType.Bri;
            if (up.Contains("MUTASI REKENING") || (up.Contains("TANGGAL TRANSAKSI") && up.Contains("CABANG")))
                return BankType.Bca;
        }

        return BankType.Unknown;
    }

    public static BankLayoutInfo? GetLayout(BankType bankType) => bankType switch
    {
        BankType.Mandiri => Mandiri,
        BankType.Bri => Bri,
        BankType.Bni => Bni,
        BankType.Bca => Bca,
        _ => null
    };
}
