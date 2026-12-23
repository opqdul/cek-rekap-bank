using System.Globalization;
using System.IO;
using System.Text.RegularExpressions;
using CekRekapBank.Models;
using ClosedXML.Excel;

namespace CekRekapBank.Services;

public static class ExcelAnalyzer
{
    private static readonly Regex TimeOnlyRegex = new(@"^\d{2}\.\d{2}\.\d{2}$", RegexOptions.Compiled);
    private static readonly Regex CrDbSuffixRegex = new(@"\s*(CR|DB)$", RegexOptions.Compiled | RegexOptions.IgnoreCase);
    private static readonly Regex MoneyTextRegex = new(@"^-?[\d,]+(\.\d{1,2})?$", RegexOptions.Compiled);

    public static WorkbookAuditResult AnalyzeFile(string filePath)
    {
        using var fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using var wb = new XLWorkbook(fs);

        var sheets = new List<SheetAuditResult>();
        foreach (var ws in wb.Worksheets)
        {
            sheets.Add(AnalyzeSheet(ws));
        }

        return new WorkbookAuditResult
        {
            FilePath = filePath,
            FileName = Path.GetFileName(filePath),
            Sheets = sheets
        };
    }

    public static SheetAuditResult AnalyzeSheet(IXLWorksheet ws)
    {
        var bankType = BankLayout.DetectBankType(ws);
        var layout = BankLayout.GetLayout(bankType);
        int lastUsedRow = ws.LastRowUsed()?.RowNumber() ?? 0;

        if (layout == null || lastUsedRow == 0)
        {
            return new SheetAuditResult
            {
                SheetName = ws.Name,
                BankType = bankType
            };
        }

        int headerRow = FindHeaderRow(ws, bankType, lastUsedRow);
        int? saldoAkhirRow = FindSaldoAkhirRow(ws, headerRow, lastUsedRow);
        int tableLimit = FindTableUpperLimit(ws, bankType, headerRow, saldoAkhirRow, lastUsedRow);
        int dataStartRow = headerRow + 1;
        int dataEndRow = FindLastNonEmptyDataRow(ws, dataStartRow, tableLimit, layout.MaxTableCol);

        var issues = new List<IssueItem>();
        int txCount = 0;
        double? prevBalance = null;
        int? prevBalanceRow = null;
        int lastTxRow = 0;
        var consumedRows = new HashSet<int>();

        for (int r = dataStartRow; r <= dataEndRow; r++)
        {
            if (consumedRows.Contains(r)) continue;

            // 1. Blank row inside data table
            if (IsRowEmpty(ws, r, layout.MaxTableCol))
            {
                // If followed immediately by a continuation row, let the continuation issue delete both rows together
                if (lastTxRow > 0 && r + 1 <= dataEndRow && IsSplitContinuationRow(ws, r + 1, bankType, layout))
                {
                    continue;
                }

                issues.Add(new IssueItem
                {
                    SheetName = ws.Name,
                    RowNumber = r,
                    RowsToDelete = new List<int> { r },
                    Type = IssueType.BlankRowInTable,
                    CanAutoFix = true,
                    IsSelected = true,
                    Description = $"Baris kosong di tengah tabel transaksi (baris {r}).",
                    BeforePreview = "(baris kosong)",
                    AfterPreview = $"Hapus baris {r}"
                });
                continue;
            }

            // 2. Split / wrapped continuation row (merge into parent row above, delete remainder)
            if (lastTxRow > 0 && IsSplitContinuationRow(ws, r, bankType, layout))
            {
                issues.Add(BuildSplitIssue(ws, lastTxRow, r, bankType, layout, consumedRows));
                continue;
            }

            // Regular or shifted transaction row
            txCount++;
            lastTxRow = r;

            // 3. Dynamic shifted-column detection (works for any shift distance, any future month)
            var shiftInfo = DetectDynamicShiftedRow(ws, r, bankType, layout);
            if (shiftInfo != null)
            {
                issues.Add(shiftInfo.Issue);
            }

            // Extract logical transaction fields (using dynamic map if shifted, so shifted rows don't cause false balance breaks)
            var tx = ExtractTransaction(ws, r, bankType, layout, shiftInfo?.SourceColMap);

            // 4. Running balance continuity check (Manual warning only)
            if (tx.Balance.HasValue)
            {
                if (prevBalance.HasValue)
                {
                    double expected = Math.Round(prevBalance.Value - tx.Debit + tx.Credit, 2);
                    double diff = Math.Round(tx.Balance.Value - expected, 2);
                    if (Math.Abs(diff) > 0.05)
                    {
                        string sign = diff > 0 ? "+" : "";
                        issues.Add(new IssueItem
                        {
                            SheetName = ws.Name,
                            RowNumber = r,
                            TargetRowNumber = prevBalanceRow,
                            Type = IssueType.BalanceBreak,
                            CanAutoFix = false,
                            IsSelected = false,
                            Description = $"Saldo meloncat dibanding baris {prevBalanceRow} (selisih {sign}{FmtMoney(diff)}). Kemungkinan ada transaksi yang terlewat.",
                            BeforePreview = $"Saldo baris {prevBalanceRow}: {FmtMoney(prevBalance)} - D {FmtMoney(tx.Debit)} + K {FmtMoney(tx.Credit)} = {FmtMoney(expected)}",
                            AfterPreview = $"Saldo tercatat di baris {r}: {FmtMoney(tx.Balance)} (selisih {sign}{FmtMoney(diff)}). Cek manual ke mutasi bank."
                        });
                    }
                }
                prevBalance = tx.Balance.Value;
                prevBalanceRow = r;
            }
        }

        var result = new SheetAuditResult
        {
            SheetName = ws.Name,
            BankType = bankType,
            HeaderRow = headerRow,
            DataStartRow = dataStartRow,
            DataEndRow = dataEndRow,
            SaldoAkhirRow = saldoAkhirRow,
            TransactionRowCount = txCount
        };
        foreach (var iss in issues)
            result.Issues.Add(iss);

        return result;
    }

    private sealed record ShiftedRowDetection(Dictionary<int, int> SourceColMap, IssueItem Issue);

    private static ShiftedRowDetection? DetectDynamicShiftedRow(
        IXLWorksheet ws,
        int row,
        BankType bankType,
        BankLayoutInfo layout)
    {
        // Collect all non-empty cells across the row (wide scan up to col 52 to catch any shift)
        int scanMax = Math.Max(layout.MaxTableCol, 52);
        var populated = new List<(int Col, IXLCell Cell, string Text)>();
        for (int c = 1; c <= scanMax; c++)
        {
            var cell = ws.Cell(row, c);
            if (!cell.IsEmpty())
            {
                string txt = GetRawText(cell).Trim();
                if (!string.IsNullOrEmpty(txt))
                    populated.Add((c, cell, txt));
            }
        }
        if (populated.Count < 3) return null;

        if (bankType == BankType.Mandiri)
        {
            return DetectMandiriShift(ws, row, populated);
        }
        if (bankType == BankType.Bri)
        {
            return DetectBriShift(ws, row, populated);
        }
        if (bankType == BankType.Bni)
        {
            return DetectBniShift(ws, row, populated);
        }
        if (bankType == BankType.Bca)
        {
            return DetectBcaShift(ws, row, populated);
        }
        return null;
    }

    private static ShiftedRowDetection? DetectMandiriShift(
        IXLWorksheet ws,
        int row,
        List<(int Col, IXLCell Cell, string Text)> populated)
    {
        // Canonical Mandiri: Date=1(A), Desc=4(D), Ref=7(G), Debit=9(I), Credit=11(K), Balance=15(O)
        // Quick check: already aligned?
        bool aligned =
            LooksLikeDateCell(ws.Cell(row, 1)) &&
            !string.IsNullOrWhiteSpace(GetRawText(ws.Cell(row, 4))) &&
            ParseNumber(ws.Cell(row, 15)).HasValue &&
            (ParseNumber(ws.Cell(row, 9)).HasValue || ParseNumber(ws.Cell(row, 11)).HasValue);
        if (aligned) return null;

        // 1. Find date cell (first date-like cell in cols 1..8)
        var dateItem = populated.FirstOrDefault(p => p.Col <= 8 && LooksLikeDateCell(p.Cell));
        if (dateItem.Cell == null) return null;

        // 2. Find money/amount cells from right side (cols > dateCol + 1)
        var moneyItems = populated
            .Where(p => p.Col > dateItem.Col + 1 && IsMoneyLikeCell(p.Cell, p.Text))
            .ToList();

        // Collapse adjacent duplicate stray numbers (e.g. formatted string and raw numeric copy)
        var dedupMoney = new List<(int Col, IXLCell Cell, string Text, double Val)>();
        foreach (var m in moneyItems)
        {
            double v = ParseNumber(m.Cell)!.Value;
            if (dedupMoney.Count > 0 && Math.Abs(dedupMoney[^1].Val - v) < 0.005 && v != 0)
            {
                // Keep the one with formatted decimals over an unformatted copy
                if (!dedupMoney[^1].Text.Contains('.') && m.Text.Contains('.'))
                    dedupMoney[^1] = (m.Col, m.Cell, m.Text, v);
                continue;
            }
            dedupMoney.Add((m.Col, m.Cell, m.Text, v));
        }

        if (dedupMoney.Count < 3) return null;

        // Last 3 money cells are Debit, Credit, Balance
        var balItem = dedupMoney[^1];
        var creditItem = dedupMoney[^2];
        var debitItem = dedupMoney[^3];

        // 3. Cells between dateCol and debitCol: Desc (first/longest text) and Ref (optional last cell before debit)
        var middle = populated.Where(p => p.Col > dateItem.Col && p.Col < debitItem.Col).ToList();
        if (middle.Count == 0) return null;

        var descItem = middle[0];
        (int Col, IXLCell Cell, string Text)? refItem = middle.Count >= 2 ? middle[^1] : null;

        // Check if anything actually shifted from canonical (1, 4, 7, 9, 11, 15)
        bool isShifted =
            dateItem.Col != 1 ||
            descItem.Col != 4 ||
            (refItem.HasValue && refItem.Value.Col != 7) ||
            debitItem.Col != 9 ||
            creditItem.Col != 11 ||
            balItem.Col != 15;
        if (!isShifted) return null;

        var map = new Dictionary<int, int>
        {
            [1] = dateItem.Col,
            [4] = descItem.Col,
            [9] = debitItem.Col,
            [11] = creditItem.Col,
            [15] = balItem.Col
        };
        if (refItem.HasValue) map[7] = refItem.Value.Col;

        int maxCol = Math.Max(18, populated.Max(p => p.Col));
        string srcCols = string.Join(", ", map.Values.OrderBy(c => c).Select(c => XLHelper.GetColumnLetterFromNumber(c)));
        var issue = new IssueItem
        {
            SheetName = ws.Name,
            RowNumber = row,
            Type = IssueType.ShiftedRow,
            CanAutoFix = true,
            IsSelected = true,
            Description = $"Data baris {row} bergeser dari kolom standar Mandiri (posisi saat ini di kolom {srcCols}).",
            BeforePreview = $"Tgl={ColRef(dateItem.Col, row)}:{dateItem.Text} | Ket={ColRef(descItem.Col, row)}:{Trunc(descItem.Text, 30)} | D={ColRef(debitItem.Col, row)}:{debitItem.Text} | K={ColRef(creditItem.Col, row)}:{creditItem.Text} | Saldo={ColRef(balItem.Col, row)}:{balItem.Text}",
            AfterPreview = "Luruskan ke kolom standar Mandiri (A, D, G, I, K, O).",
            DynamicSourceColMap = map,
            ShiftedMaxColToClear = maxCol
        };

        return new ShiftedRowDetection(map, issue);
    }

    private static ShiftedRowDetection? DetectBriShift(
        IXLWorksheet ws,
        int row,
        List<(int Col, IXLCell Cell, string Text)> populated)
    {
        // Canonical BRI: Date=1(A), Desc=5(E), Teller=17(Q, optional), Debit=21(U), Credit=30(AD), Balance=37(AK)
        bool hasStrayRightOfBalance = populated.Any(p => p.Col > 37 && p.Col != 44 && IsMoneyLikeCell(p.Cell, p.Text));
        bool aligned =
            LooksLikeDateCell(ws.Cell(row, 1)) &&
            !string.IsNullOrWhiteSpace(GetRawText(ws.Cell(row, 5))) &&
            ParseNumber(ws.Cell(row, 21)).HasValue &&
            ParseNumber(ws.Cell(row, 30)).HasValue &&
            ParseNumber(ws.Cell(row, 37)).HasValue &&
            !hasStrayRightOfBalance &&
            !populated.Any(p => p.Col > 5 && p.Col < 21 && p.Col != 17);
        if (aligned) return null;

        // 1. Date cell
        var dateItem = populated.FirstOrDefault(p => p.Col <= 8 && LooksLikeDateCell(p.Cell));
        if (dateItem.Cell == null) return null;

        // 2. Desc cell (first cell right after date)
        var descItem = populated.FirstOrDefault(p => p.Col > dateItem.Col && p.Col <= 16);
        if (descItem.Cell == null) return null;

        // 3. Cells to the right of Desc: optional Teller + Debit + Credit + Balance (+ optional duplicate Balance)
        var rightItems = populated.Where(p => p.Col > descItem.Col).ToList();
        // Money cells in BRI carry decimal formatting like "0.00" or "1,000.00"
        var moneyItems = rightItems
            .Where(p => IsBriMoneyCell(p.Cell, p.Text))
            .Select(p => (p.Col, p.Cell, p.Text, Val: ParseNumber(p.Cell)!.Value))
            .ToList();

        if (moneyItems.Count < 3) return null;

        // First 3 decimal amount cells left-to-right are always Debit, Credit, Balance.
        // Any 4th money cell further right (such as stray/duplicate Balance in AQ) is discarded.
        var debitItem = moneyItems[0];
        var creditItem = moneyItems[1];
        var balItem = moneyItems[2];

        // Optional Teller cell: any non-empty cell strictly between descCol and debitCol
        var tellerCandidates = rightItems.Where(p => p.Col < debitItem.Col).ToList();
        (int Col, IXLCell Cell, string Text)? tellerItem = tellerCandidates.Count > 0 ? tellerCandidates[0] : null;

        bool isShifted =
            dateItem.Col != 1 ||
            descItem.Col != 5 ||
            (tellerItem.HasValue && tellerItem.Value.Col != 17) ||
            debitItem.Col != 21 ||
            creditItem.Col != 30 ||
            balItem.Col != 37 ||
            hasStrayRightOfBalance;
        if (!isShifted) return null;

        var map = new Dictionary<int, int>
        {
            [1] = dateItem.Col,
            [5] = descItem.Col,
            [21] = debitItem.Col,
            [30] = creditItem.Col,
            [37] = balItem.Col
        };
        if (tellerItem.HasValue) map[17] = tellerItem.Value.Col;

        int maxCol = Math.Max(49, populated.Max(p => p.Col));
        string srcCols = string.Join(", ", map.Values.OrderBy(c => c).Select(c => XLHelper.GetColumnLetterFromNumber(c)));
        var issue = new IssueItem
        {
            SheetName = ws.Name,
            RowNumber = row,
            Type = IssueType.ShiftedRow,
            CanAutoFix = true,
            IsSelected = true,
            Description = $"Data baris {row} bergeser dari kolom standar BRI (posisi saat ini di kolom {srcCols}).",
            BeforePreview = $"Teller={(tellerItem.HasValue ? ColRef(tellerItem.Value.Col, row) + ":" + tellerItem.Value.Text : "-")} | D={ColRef(debitItem.Col, row)}:{debitItem.Text} | K={ColRef(creditItem.Col, row)}:{creditItem.Text} | Saldo={ColRef(balItem.Col, row)}:{balItem.Text}",
            AfterPreview = "Luruskan ke kolom standar BRI (A, E, Q, U, AD, AK).",
            DynamicSourceColMap = map,
            ShiftedMaxColToClear = maxCol
        };

        return new ShiftedRowDetection(map, issue);
    }

    private static ShiftedRowDetection? DetectBniShift(
        IXLWorksheet ws,
        int row,
        List<(int Col, IXLCell Cell, string Text)> populated)
    {
        // Canonical BNI: Date=1(A), Branch=2(B), Journal=5(E), Desc=6(F), Amount=15(O), DbCr=17(Q), Balance=18(R)
        string dcCanonical = GetRawText(ws.Cell(row, 17)).Trim().ToUpperInvariant();
        bool aligned =
            LooksLikeDateCell(ws.Cell(row, 1)) &&
            (dcCanonical == "D" || dcCanonical == "C") &&
            ParseNumber(ws.Cell(row, 15)).HasValue &&
            ParseNumber(ws.Cell(row, 18)).HasValue &&
            !string.IsNullOrWhiteSpace(GetRawText(ws.Cell(row, 6)));
        if (aligned) return null;

        // Find Db/Cr cell ("D" or "C")
        var dcItem = populated.LastOrDefault(p => p.Col >= 10 &&
            (p.Text.Equals("D", StringComparison.OrdinalIgnoreCase) || p.Text.Equals("C", StringComparison.OrdinalIgnoreCase)));
        if (dcItem.Cell == null) return null;

        var dateItem = populated.FirstOrDefault(p => p.Col <= 6 && LooksLikeDateCell(p.Cell));
        if (dateItem.Cell == null) return null;

        var balItem = populated.FirstOrDefault(p => p.Col > dcItem.Col && IsMoneyLikeCell(p.Cell, p.Text));
        var amtItem = populated.LastOrDefault(p => p.Col < dcItem.Col && IsMoneyLikeCell(p.Cell, p.Text));
        if (balItem.Cell == null || amtItem.Cell == null) return null;

        var middle = populated.Where(p => p.Col > dateItem.Col && p.Col < amtItem.Col).ToList();
        if (middle.Count == 0) return null;

        var descItem = middle[^1];
        (int Col, IXLCell Cell, string Text)? branchItem = middle.Count >= 2 ? middle[0] : null;
        (int Col, IXLCell Cell, string Text)? journalItem = middle.Count >= 3 ? middle[1] : null;

        bool isShifted =
            dateItem.Col != 1 ||
            (branchItem.HasValue && branchItem.Value.Col != 2) ||
            (journalItem.HasValue && journalItem.Value.Col != 5) ||
            descItem.Col != 6 ||
            amtItem.Col != 15 ||
            dcItem.Col != 17 ||
            balItem.Col != 18;
        if (!isShifted) return null;

        var map = new Dictionary<int, int>
        {
            [1] = dateItem.Col,
            [6] = descItem.Col,
            [15] = amtItem.Col,
            [17] = dcItem.Col,
            [18] = balItem.Col
        };
        if (branchItem.HasValue) map[2] = branchItem.Value.Col;
        if (journalItem.HasValue) map[5] = journalItem.Value.Col;

        int maxCol = Math.Max(24, populated.Max(p => p.Col));
        string srcCols = string.Join(", ", map.Values.OrderBy(c => c).Select(c => XLHelper.GetColumnLetterFromNumber(c)));
        var issue = new IssueItem
        {
            SheetName = ws.Name,
            RowNumber = row,
            Type = IssueType.ShiftedRow,
            CanAutoFix = true,
            IsSelected = true,
            Description = $"Data baris {row} bergeser dari kolom standar BNI (posisi saat ini di kolom {srcCols}).",
            BeforePreview = $"Tgl={ColRef(dateItem.Col, row)}:{dateItem.Text} | Jumlah={ColRef(amtItem.Col, row)}:{amtItem.Text} ({dcItem.Text}) | Saldo={ColRef(balItem.Col, row)}:{balItem.Text}",
            AfterPreview = "Luruskan ke kolom standar BNI (A, B, E, F, O, Q, R).",
            DynamicSourceColMap = map,
            ShiftedMaxColToClear = maxCol
        };

        return new ShiftedRowDetection(map, issue);
    }

    private static ShiftedRowDetection? DetectBcaShift(
        IXLWorksheet ws,
        int row,
        List<(int Col, IXLCell Cell, string Text)> populated)
    {
        // Canonical BCA: Date=1(A), Desc=2(B), Branch=3(C), Amount=4(D, ends CR/DB), Balance=5(E)
        string dText = GetRawText(ws.Cell(row, 4)).Trim();
        bool aligned =
            LooksLikeDateCell(ws.Cell(row, 1)) &&
            (dText.EndsWith("CR", StringComparison.OrdinalIgnoreCase) || dText.EndsWith("DB", StringComparison.OrdinalIgnoreCase)) &&
            ParseNumber(ws.Cell(row, 5)).HasValue;
        if (aligned) return null;

        var amtItem = populated.FirstOrDefault(p =>
            p.Text.EndsWith("CR", StringComparison.OrdinalIgnoreCase) || p.Text.EndsWith("DB", StringComparison.OrdinalIgnoreCase));
        if (amtItem.Cell == null) return null;

        var dateItem = populated.FirstOrDefault(p => p.Col < amtItem.Col && LooksLikeDateCell(p.Cell));
        var balItem = populated.FirstOrDefault(p => p.Col > amtItem.Col && IsMoneyLikeCell(p.Cell, p.Text));
        if (dateItem.Cell == null || balItem.Cell == null) return null;

        var middle = populated.Where(p => p.Col > dateItem.Col && p.Col < amtItem.Col).ToList();
        if (middle.Count == 0) return null;

        var descItem = middle[0];
        (int Col, IXLCell Cell, string Text)? branchItem = middle.Count >= 2 ? middle[^1] : null;

        bool isShifted =
            dateItem.Col != 1 ||
            descItem.Col != 2 ||
            (branchItem.HasValue && branchItem.Value.Col != 3) ||
            amtItem.Col != 4 ||
            balItem.Col != 5;
        if (!isShifted) return null;

        var map = new Dictionary<int, int>
        {
            [1] = dateItem.Col,
            [2] = descItem.Col,
            [4] = amtItem.Col,
            [5] = balItem.Col
        };
        if (branchItem.HasValue) map[3] = branchItem.Value.Col;

        int maxCol = Math.Max(7, populated.Max(p => p.Col));
        string srcCols = string.Join(", ", map.Values.OrderBy(c => c).Select(c => XLHelper.GetColumnLetterFromNumber(c)));
        var issue = new IssueItem
        {
            SheetName = ws.Name,
            RowNumber = row,
            Type = IssueType.ShiftedRow,
            CanAutoFix = true,
            IsSelected = true,
            Description = $"Data baris {row} bergeser dari kolom standar BCA (posisi saat ini di kolom {srcCols}).",
            BeforePreview = $"Tgl={ColRef(dateItem.Col, row)}:{dateItem.Text} | Jumlah={ColRef(amtItem.Col, row)}:{amtItem.Text} | Saldo={ColRef(balItem.Col, row)}:{balItem.Text}",
            AfterPreview = "Luruskan ke kolom standar BCA (A, B, C, D, E).",
            DynamicSourceColMap = map,
            ShiftedMaxColToClear = maxCol
        };

        return new ShiftedRowDetection(map, issue);
    }

    private static bool IsMoneyLikeCell(IXLCell cell, string text)
    {
        if (cell.DataType == XLDataType.Number)
        {
            double v = cell.GetDouble();
            // Exclude Excel serial dates (~40000..60000) when checking unformatted numbers
            if (cell.Style.NumberFormat.Format.Contains("yy", StringComparison.OrdinalIgnoreCase))
                return false;
            return !double.IsNaN(v) && !double.IsInfinity(v);
        }
        if (string.IsNullOrWhiteSpace(text) || text == "-") return false;
        string cleaned = CrDbSuffixRegex.Replace(text.Trim(), string.Empty).Trim();
        return MoneyTextRegex.IsMatch(cleaned) && ParseNumber(cell).HasValue;
    }

    private static bool IsBriMoneyCell(IXLCell cell, string text)
    {
        // In BRI statements, Teller IDs are plain integers,
        // whereas Debit/Credit/Balance carry decimal places or a decimal number format.
        if (string.IsNullOrWhiteSpace(text)) return false;
        if (text.Contains('.') && MoneyTextRegex.IsMatch(text.Trim()))
            return ParseNumber(cell).HasValue;
        if (cell.DataType == XLDataType.Number &&
            cell.Style.NumberFormat.Format.Contains(".00", StringComparison.Ordinal))
            return true;
        return false;
    }

    private static int FindHeaderRow(IXLWorksheet ws, BankType bankType, int lastUsedRow)
    {
        int limit = Math.Min(15, lastUsedRow);
        for (int r = 1; r <= limit; r++)
        {
            string combined = string.Join(" ",
                Enumerable.Range(1, 25)
                    .Select(c => GetRawText(ws.Cell(r, c)))
                    .Where(s => !string.IsNullOrWhiteSpace(s)));
            string up = combined.ToUpperInvariant();

            if (bankType == BankType.Mandiri && (up.Contains("POSTING DATE") || (up.Contains("REMARK") && up.Contains("DEBIT"))))
                return r;
            if (bankType == BankType.Bri && (up.Contains("TANGGAL TRANSAKSI") || up.Contains("URAIAN TRANSAKSI")))
                return r;
            if (bankType == BankType.Bni && (up.Contains("POST DATE") || up.Contains("JOURNAL NO")))
                return r;
            if (bankType == BankType.Bca && up.Contains("TANGGAL TRANSAKSI") && up.Contains("KETERANGAN"))
                return r;
        }
        return bankType == BankType.Mandiri ? 5 : 7;
    }

    private static int? FindSaldoAkhirRow(IXLWorksheet ws, int headerRow, int lastUsedRow)
    {
        for (int r = lastUsedRow; r > headerRow; r--)
        {
            for (int c = 1; c <= 45; c++)
            {
                string t = GetRawText(ws.Cell(r, c));
                if (!string.IsNullOrWhiteSpace(t) && t.Contains("SALDO AKHIR", StringComparison.OrdinalIgnoreCase))
                    return r;
            }
        }
        return null;
    }

    private static int FindTableUpperLimit(IXLWorksheet ws, BankType bankType, int headerRow, int? saldoAkhirRow, int lastUsedRow)
    {
        int limit = saldoAkhirRow.HasValue ? saldoAkhirRow.Value - 1 : lastUsedRow;
        if (bankType == BankType.Bca)
        {
            for (int r = limit; r > headerRow; r--)
            {
                string a = GetRawText(ws.Cell(r, 1)).Trim();
                if (a.Equals("Saldo Awal", StringComparison.OrdinalIgnoreCase))
                {
                    limit = r - 1;
                    break;
                }
            }
        }
        return limit;
    }

    private static int FindLastNonEmptyDataRow(IXLWorksheet ws, int startRow, int upperLimit, int maxCol)
    {
        for (int r = upperLimit; r >= startRow; r--)
        {
            if (!IsRowEmpty(ws, r, maxCol))
                return r;
        }
        return startRow - 1;
    }

    private static bool IsRowEmpty(IXLWorksheet ws, int row, int maxCol)
    {
        for (int c = 1; c <= maxCol; c++)
        {
            var cell = ws.Cell(row, c);
            if (!cell.IsEmpty() || cell.HasFormula)
            {
                if (!string.IsNullOrWhiteSpace(GetRawText(cell)) || cell.HasFormula)
                    return false;
            }
        }
        return true;
    }

    private static bool IsSplitContinuationRow(IXLWorksheet ws, int row, BankType bankType, BankLayoutInfo layout)
    {
        if (bankType == BankType.Mandiri)
        {
            // Must not have a date anywhere in cols 1..5
            for (int c = 1; c <= 5; c++)
            {
                if (LooksLikeDateCell(ws.Cell(row, c))) return false;
            }

            // Must not have money amounts on the right half (cols 9..20)
            for (int c = 9; c <= 20; c++)
            {
                if (!ws.Cell(row, c).IsEmpty() && !string.IsNullOrWhiteSpace(GetRawText(ws.Cell(row, c))))
                    return false;
            }

            // Must have continuation text in cols 4..6 (D..F)
            for (int c = 4; c <= 6; c++)
            {
                if (!string.IsNullOrWhiteSpace(GetRawText(ws.Cell(row, c))))
                    return true;
            }
            return false;
        }

        if (bankType == BankType.Bni)
        {
            // BNI continuation row: no Journal/Amount/DbCr/Balance (cols 5 and 14..22)
            if (!string.IsNullOrWhiteSpace(GetRawText(ws.Cell(row, 5)))) return false;
            for (int c = 14; c <= 22; c++)
            {
                if (!ws.Cell(row, c).IsEmpty() && !string.IsNullOrWhiteSpace(GetRawText(ws.Cell(row, c))))
                    return false;
            }

            string a = GetRawText(ws.Cell(row, 1)).Trim();
            bool aIsEmptyOrTime = string.IsNullOrWhiteSpace(a) || TimeOnlyRegex.IsMatch(a);
            if (!aIsEmptyOrTime) return false;

            string b = GetRawText(ws.Cell(row, 2));
            string f = GetContinuationText(ws.Cell(row, 6));
            string g = GetContinuationText(ws.Cell(row, 7));
            return !string.IsNullOrWhiteSpace(f) || !string.IsNullOrWhiteSpace(g) || !string.IsNullOrWhiteSpace(b);
        }

        if (bankType == BankType.Bri)
        {
            for (int c = 1; c <= 4; c++)
            {
                if (LooksLikeDateCell(ws.Cell(row, c))) return false;
            }
            for (int c = 17; c <= 49; c++)
            {
                if (!ws.Cell(row, c).IsEmpty() && !string.IsNullOrWhiteSpace(GetRawText(ws.Cell(row, c))))
                    return false;
            }
            for (int c = 5; c <= 8; c++)
            {
                if (!string.IsNullOrWhiteSpace(GetRawText(ws.Cell(row, c))))
                    return true;
            }
            return false;
        }

        if (bankType == BankType.Bca)
        {
            if (!string.IsNullOrWhiteSpace(GetRawText(ws.Cell(row, 1)))) return false;
            if (!ws.Cell(row, 4).IsEmpty() || !ws.Cell(row, 5).IsEmpty()) return false;
            return !string.IsNullOrWhiteSpace(GetRawText(ws.Cell(row, 2)));
        }

        return false;
    }

    private static IssueItem BuildSplitIssue(
        IXLWorksheet ws,
        int parentRow,
        int contRow,
        BankType bankType,
        BankLayoutInfo layout,
        HashSet<int> consumedRows)
    {
        var rowsToDelete = new List<int>();
        for (int b = parentRow + 1; b < contRow; b++)
        {
            if (IsRowEmpty(ws, b, layout.MaxTableCol))
            {
                rowsToDelete.Add(b);
                consumedRows.Add(b);
            }
        }
        rowsToDelete.Add(contRow);

        string parentDesc = GetRawText(ws.Cell(parentRow, layout.DescCol));
        string contDesc = string.Empty;
        string? mergedBranch = null;
        string? mergedDate = null;

        if (bankType == BankType.Mandiri)
        {
            for (int c = 4; c <= 6; c++)
            {
                contDesc = GetContinuationText(ws.Cell(contRow, c));
                if (!string.IsNullOrWhiteSpace(contDesc)) break;
            }
        }
        else if (bankType == BankType.Bni)
        {
            contDesc = GetContinuationText(ws.Cell(contRow, 6), parentDesc);
            if (string.IsNullOrWhiteSpace(contDesc))
                contDesc = GetContinuationText(ws.Cell(contRow, 7), parentDesc);

            string contBranch = GetRawText(ws.Cell(contRow, 2));
            if (!string.IsNullOrWhiteSpace(contBranch))
            {
                string parentBranch = GetRawText(ws.Cell(parentRow, 2));
                mergedBranch = JoinText(parentBranch, contBranch);
            }

            string contTime = GetRawText(ws.Cell(contRow, 1)).Trim();
            if (TimeOnlyRegex.IsMatch(contTime))
            {
                var parentDateCell = ws.Cell(parentRow, 1);
                if (TryGetDateTime(parentDateCell, out var dt))
                {
                    mergedDate = $"{dt.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture)} {contTime}";
                }
                else
                {
                    string pd = GetRawText(parentDateCell).Trim();
                    mergedDate = string.IsNullOrWhiteSpace(pd) ? contTime : $"{pd} {contTime}";
                }
            }
        }
        else if (bankType == BankType.Bri)
        {
            for (int c = 5; c <= 8; c++)
            {
                contDesc = GetContinuationText(ws.Cell(contRow, c));
                if (!string.IsNullOrWhiteSpace(contDesc)) break;
            }
        }
        else if (bankType == BankType.Bca)
        {
            contDesc = GetContinuationText(ws.Cell(contRow, 2));
        }

        string mergedDesc = JoinText(parentDesc, contDesc);
        string gapNote = rowsToDelete.Count > 1
            ? $" (termasuk baris kosong {string.Join(", ", rowsToDelete.Take(rowsToDelete.Count - 1))})"
            : string.Empty;

        return new IssueItem
        {
            SheetName = ws.Name,
            RowNumber = contRow,
            TargetRowNumber = parentRow,
            RowsToDelete = rowsToDelete,
            Type = IssueType.SplitContinuationRow,
            CanAutoFix = true,
            IsSelected = true,
            Description = $"Keterangan dari baris {parentRow} terpotong ke baris {contRow}{gapNote}.",
            BeforePreview = $"Baris {parentRow}: \"{Trunc(parentDesc, 45)}\" + Baris {contRow}: \"{Trunc(contDesc, 45)}\"",
            AfterPreview = $"Gabung ke baris {parentRow}: \"{Trunc(mergedDesc, 75)}\", lalu hapus baris {string.Join(" & ", rowsToDelete)}",
            MergedTextDesc = mergedDesc,
            MergedTextBranch = mergedBranch,
            MergedTextDate = mergedDate
        };
    }

    private sealed record TxRecord(double Debit, double Credit, double? Balance);

    private static TxRecord ExtractTransaction(
        IXLWorksheet ws,
        int row,
        BankType bankType,
        BankLayoutInfo layout,
        Dictionary<int, int>? dynamicMap)
    {
        int Col(int canonical) => (dynamicMap != null && dynamicMap.TryGetValue(canonical, out int src)) ? src : canonical;

        double debit = 0;
        double credit = 0;
        double? balance = null;

        if (bankType == BankType.Mandiri)
        {
            debit = ParseNumber(ws.Cell(row, Col(9))) ?? 0;
            credit = ParseNumber(ws.Cell(row, Col(11))) ?? 0;
            balance = ParseNumber(ws.Cell(row, Col(15)));
        }
        else if (bankType == BankType.Bri)
        {
            debit = ParseNumber(ws.Cell(row, Col(21))) ?? 0;
            credit = ParseNumber(ws.Cell(row, Col(30))) ?? 0;
            balance = ParseNumber(ws.Cell(row, Col(37)));
        }
        else if (bankType == BankType.Bni)
        {
            double amt = ParseNumber(ws.Cell(row, Col(15))) ?? 0;
            string dc = GetRawText(ws.Cell(row, Col(17))).Trim().ToUpperInvariant();
            debit = dc == "D" ? amt : 0;
            credit = dc == "C" ? amt : 0;
            balance = ParseNumber(ws.Cell(row, Col(18)));
        }
        else if (bankType == BankType.Bca)
        {
            int cAmt = Col(4);
            string amtStr = GetRawText(ws.Cell(row, cAmt)).Trim();
            double amt = ParseNumber(ws.Cell(row, cAmt)) ?? 0;
            if (amtStr.EndsWith("DB", StringComparison.OrdinalIgnoreCase)) debit = amt;
            else if (amtStr.EndsWith("CR", StringComparison.OrdinalIgnoreCase)) credit = amt;
            balance = ParseNumber(ws.Cell(row, Col(5)));
        }

        return new TxRecord(debit, credit, balance);
    }

    public static string GetRawText(IXLCell cell)
    {
        if (cell.IsEmpty()) return string.Empty;
        if (cell.DataType == XLDataType.Error)
        {
            try { return cell.Value.GetError().ToString(); }
            catch { return "#ERROR!"; }
        }
        if (cell.DataType == XLDataType.Text)
            return cell.GetString();
        if (cell.DataType == XLDataType.DateTime)
            return cell.GetDateTime().ToString("dd/MM/yyyy HH:mm:ss", CultureInfo.InvariantCulture);
        return cell.GetFormattedString();
    }

    public static string GetContinuationText(IXLCell cell, string? parentDesc = null)
    {
        if (cell.IsEmpty()) return string.Empty;
        if (cell.DataType == XLDataType.Number)
        {
            double val = cell.GetDouble();
            if (Math.Abs(val - Math.Round(val)) < 1e-6 && Math.Abs(val) >= 1e9)
            {
                string digits = Convert.ToInt64(Math.Round(val)).ToString(CultureInfo.InvariantCulture);
                if (digits.Length == 11 && !string.IsNullOrEmpty(parentDesc) &&
                    parentDesc.Contains("0000000000000000", StringComparison.Ordinal))
                {
                    digits = "0" + digits;
                }
                return digits;
            }
            return val.ToString("0.################", CultureInfo.InvariantCulture);
        }
        return GetRawText(cell).Trim();
    }

    public static bool LooksLikeDateCell(IXLCell cell)
    {
        if (cell.IsEmpty()) return false;
        if (cell.DataType == XLDataType.DateTime) return true;
        if (cell.DataType == XLDataType.Number)
        {
            double v = cell.GetDouble();
            return v >= 40000 && v <= 60000;
        }
        string s = GetRawText(cell).Trim();
        return Regex.IsMatch(s, @"^\d{2}/\d{2}/\d{2,4}");
    }

    public static bool TryGetDateTime(IXLCell cell, out DateTime dt)
    {
        if (cell.DataType == XLDataType.DateTime)
        {
            dt = cell.GetDateTime();
            return true;
        }
        if (cell.DataType == XLDataType.Number)
        {
            double v = cell.GetDouble();
            if (v >= 40000 && v <= 60000)
            {
                dt = DateTime.FromOADate(v);
                return true;
            }
        }
        string s = GetRawText(cell).Trim();
        string[] fmts = { "dd/MM/yyyy HH.mm.ss", "dd/MM/yyyy HH:mm:ss", "dd/MM/yyyy H:mm:ss", "d/M/yyyy H:mm:ss", "dd/MM/yy H:mm:ss", "dd/MM/yyyy" };
        if (DateTime.TryParseExact(s, fmts, CultureInfo.InvariantCulture, DateTimeStyles.None, out dt))
            return true;
        dt = default;
        return false;
    }

    public static double? ParseNumber(IXLCell cell)
    {
        if (cell.IsEmpty()) return null;
        if (cell.DataType == XLDataType.Number)
            return cell.GetDouble();

        string s = GetRawText(cell).Trim();
        if (string.IsNullOrEmpty(s) || s == "-") return null;

        s = CrDbSuffixRegex.Replace(s, string.Empty).Trim();
        s = s.Replace(",", string.Empty);
        if (double.TryParse(s, NumberStyles.Float | NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out double val))
            return val;

        return null;
    }

    public static string JoinText(string a, string b)
    {
        string left = a?.TrimEnd() ?? string.Empty;
        string right = b?.TrimStart() ?? string.Empty;
        if (string.IsNullOrEmpty(left)) return right;
        if (string.IsNullOrEmpty(right)) return left;
        return $"{left} {right}";
    }

    private static string ColRef(int col, int row) => $"{XLHelper.GetColumnLetterFromNumber(col)}{row}";

    private static string Trunc(string s, int maxLen)
    {
        if (string.IsNullOrEmpty(s)) return string.Empty;
        string oneLine = s.Replace("\r", " ").Replace("\n", " ");
        return oneLine.Length <= maxLen ? oneLine : oneLine[..(maxLen - 3)] + "...";
    }

    private static string FmtMoney(double? v)
        => v.HasValue ? v.Value.ToString("#,##0.00", new CultureInfo("id-ID")) : "-";
}
