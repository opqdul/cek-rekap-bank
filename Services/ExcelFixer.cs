using System.IO;
using System.Text.RegularExpressions;
using CekRekapBank.Models;
using ClosedXML.Excel;

namespace CekRekapBank.Services;

public static class ExcelFixer
{
    public static FixExecutionReport ApplyFixes(
        WorkbookAuditResult audit,
        FixOptions options,
        string outputPath)
    {
        var report = new FixExecutionReport
        {
            SourceFilePath = audit.FilePath,
            OutputFilePath = outputPath,
            RemainingManualWarnings = audit.TotalManualChecks
        };

        using var fs = new FileStream(audit.FilePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using var wb = new XLWorkbook(fs);

        foreach (var sheetAudit in audit.Sheets)
        {
            if (!wb.Worksheets.TryGetWorksheet(sheetAudit.SheetName, out var ws))
                continue;

            var layout = BankLayout.GetLayout(sheetAudit.BankType);
            if (layout == null)
                continue;

            var selected = sheetAudit.Issues.Where(i => i.CanAutoFix && i.IsSelected).ToList();
            bool shouldUnmerge = options.UnmergeForSort &&
                (sheetAudit.BankType == BankType.Mandiri || sheetAudit.BankType == BankType.Bri || sheetAudit.BankType == BankType.Bni);

            if (selected.Count == 0 && !shouldUnmerge)
                continue;

            // Phase 1: Fix dynamically detected shifted rows (in place, before row deletion)
            var shiftedIssues = selected.Where(i => i.Type == IssueType.ShiftedRow).ToList();
            var relocatedBalanceRows = new HashSet<int>();
            if (shiftedIssues.Count > 0)
            {
                int templateRow = FindCleanTemplateRow(ws, sheetAudit, layout, shiftedIssues.Select(s => s.RowNumber).ToHashSet());
                foreach (var sh in shiftedIssues)
                {
                    if (sh.DynamicSourceColMap == null || sh.DynamicSourceColMap.Count == 0)
                        continue;

                    // Remember if this row had its balance moved into canonical BalanceCol (so formulas pointing to the old cell stay valid)
                    if (sh.DynamicSourceColMap.TryGetValue(layout.BalanceCol, out int oldBalCol) && oldBalCol != layout.BalanceCol)
                        relocatedBalanceRows.Add(sh.RowNumber);
                    else if (sheetAudit.BankType == BankType.Bri && sh.ShiftedMaxColToClear > layout.BalanceCol)
                        relocatedBalanceRows.Add(sh.RowNumber);

                    FixShiftedRowDynamic(ws, sh.RowNumber, sh.DynamicSourceColMap, sh.ShiftedMaxColToClear, layout, templateRow);
                    report.ShiftedRowsFixed++;
                }

                // If a valid (non-error) formula on SALDO AKHIR pointed to a cell we just moved,
                // update only that specific moved reference without touching any #REF! or other formulas.
                if (relocatedBalanceRows.Count > 0 && sheetAudit.SaldoAkhirRow.HasValue)
                {
                    UpdateRelocatedBalanceFormulas(ws, sheetAudit.SaldoAkhirRow.Value, relocatedBalanceRows, layout);
                }

                report.Details.Add($"[{ws.Name}] {shiftedIssues.Count} baris kolom bergeser diluruskan ke kolom standar {sheetAudit.BankLabel}.");
            }

            // Phase 2: Merge split continuation rows into parent row above, queue remainder rows for deletion
            var rowsToDelete = new HashSet<int>();
            var splitParentsToFlatten = new HashSet<int>();
            var splitIssues = selected
                .Where(i => i.Type == IssueType.SplitContinuationRow)
                .OrderBy(i => i.RowNumber)
                .ToList();

            foreach (var sp in splitIssues)
            {
                if (!sp.TargetRowNumber.HasValue) continue;
                int parentRow = sp.TargetRowNumber.Value;

                if (!string.IsNullOrEmpty(sp.MergedTextDesc))
                {
                    string currentDesc = ExcelAnalyzer.GetRawText(ws.Cell(parentRow, layout.DescCol));
                    string targetText = sp.MergedTextDesc;
                    if (!string.IsNullOrEmpty(currentDesc) && !targetText.StartsWith(currentDesc, StringComparison.Ordinal))
                    {
                        string contText = ExcelAnalyzer.GetContinuationText(ws.Cell(sp.RowNumber, layout.DescCol), currentDesc);
                        if (string.IsNullOrWhiteSpace(contText) && sheetAudit.BankType == BankType.Bni)
                            contText = ExcelAnalyzer.GetContinuationText(ws.Cell(sp.RowNumber, 7), currentDesc);
                        targetText = ExcelAnalyzer.JoinText(currentDesc, contText);
                    }
                    ws.Cell(parentRow, layout.DescCol).Value = targetText;
                }

                if (!string.IsNullOrEmpty(sp.MergedTextBranch) && layout.BranchCol.HasValue)
                {
                    ws.Cell(parentRow, layout.BranchCol.Value).Value = sp.MergedTextBranch;
                }

                if (!string.IsNullOrEmpty(sp.MergedTextDate))
                {
                    var dateCell = ws.Cell(parentRow, layout.DateCol);
                    dateCell.Style.NumberFormat.Format = "@";
                    dateCell.Value = sp.MergedTextDate;
                }

                splitParentsToFlatten.Add(parentRow);
                foreach (int delR in sp.RowsToDelete)
                    rowsToDelete.Add(delR);

                report.SplitRowsMerged++;
            }
            if (splitIssues.Count > 0)
            {
                report.Details.Add($"[{ws.Name}] {splitIssues.Count} baris terpotong digabung ke baris atas dan baris sisanya dihapus.");
            }

            // Phase 3: Queue standalone blank rows for deletion
            var blankIssues = selected.Where(i => i.Type == IssueType.BlankRowInTable).ToList();
            foreach (var bl in blankIssues)
            {
                foreach (int delR in bl.RowsToDelete)
                    rowsToDelete.Add(delR);
                report.BlankRowsDeleted++;
            }
            if (blankIssues.Count > 0)
            {
                report.Details.Add($"[{ws.Name}] {blankIssues.Count} baris kosong di tengah tabel dihapus.");
            }

            // Phase 4: Safely flatten vertical merges touching deleted rows/split parents, then delete rows bottom-up
            if (rowsToDelete.Count > 0)
            {
                FlattenVerticalMergesForDeletion(ws, rowsToDelete, splitParentsToFlatten);

                var sortedDesc = rowsToDelete.OrderByDescending(r => r).ToList();
                int idx = 0;
                while (idx < sortedDesc.Count)
                {
                    int blockBottom = sortedDesc[idx];
                    int blockTop = blockBottom;
                    while (idx + 1 < sortedDesc.Count && sortedDesc[idx + 1] == blockTop - 1)
                    {
                        idx++;
                        blockTop = sortedDesc[idx];
                    }
                    UnmergeInsideRowBand(ws, blockTop, blockBottom);
                    ws.Rows(blockTop, blockBottom).Delete();
                    idx++;
                }
            }

            // Phase 5: Layout-safe unmerge for Excel Sort/Filter (Mandiri, BRI, BNI only; BCA already has 0 merges)
            if (shouldUnmerge)
            {
                int unmergedCount = PrepareSheetForSort(ws, sheetAudit.BankType, layout);
                if (unmergedCount > 0)
                {
                    report.SheetsPreparedForSort++;
                    report.Details.Add($"[{ws.Name}] {unmergedCount} merge cell baris transaksi dilepas dan lebar kolom dirapikan (siap Sort/Filter di Excel).");
                }
            }
        }

        string? outDir = Path.GetDirectoryName(outputPath);
        if (!string.IsNullOrEmpty(outDir))
            Directory.CreateDirectory(outDir);

        wb.SaveAs(outputPath);
        return report;
    }

    private static int FindCleanTemplateRow(IXLWorksheet ws, SheetAuditResult sheetAudit, BankLayoutInfo layout, HashSet<int> shiftedRows)
    {
        for (int r = sheetAudit.DataStartRow; r <= sheetAudit.DataEndRow; r++)
        {
            if (shiftedRows.Contains(r)) continue;
            if (!ws.Cell(r, layout.DateCol).IsEmpty() && !ws.Cell(r, layout.BalanceCol).IsEmpty())
                return r;
        }
        return sheetAudit.DataStartRow;
    }

    private static void FixShiftedRowDynamic(
        IXLWorksheet ws,
        int row,
        Dictionary<int, int> sourceColMap,
        int maxColToClear,
        BankLayoutInfo layout,
        int templateRow)
    {
        // Capture existing fill from the description source column so category highlight is never lost
        int descSrcCol = sourceColMap.TryGetValue(layout.DescCol, out int dCol) ? dCol : layout.DescCol;
        var probeFill = ws.Cell(row, descSrcCol).Style.Fill;
        XLColor? rowHighlight = probeFill.PatternType != XLFillPatternValues.None
            ? probeFill.BackgroundColor
            : null;

        // Snapshot all values and date/number formats from mapped source columns
        var captured = new Dictionary<int, (XLCellValue Val, string NumFmt)>();
        foreach (var kv in sourceColMap)
        {
            var srcCell = ws.Cell(row, kv.Value);
            captured[kv.Key] = (srcCell.Value, srcCell.Style.NumberFormat.Format);
        }

        UnmergeInsideRowBand(ws, row, row);
        int clearLimit = Math.Max(maxColToClear, layout.MaxTableCol);
        for (int c = 1; c <= clearLimit; c++)
            ws.Cell(row, c).Clear(XLClearOptions.Contents);

        // Copy clean baseline cell styles from template row across standard columns
        if (templateRow > 0 && templateRow != row)
        {
            for (int c = 1; c <= layout.ColorEndCol; c++)
                ws.Cell(row, c).Style = ws.Cell(templateRow, c).Style;
        }

        // Write values into canonical target columns
        foreach (var kv in captured)
        {
            var dst = ws.Cell(row, kv.Key);
            dst.Value = kv.Value.Val;
            if (kv.Key == layout.DateCol && !string.IsNullOrEmpty(kv.Value.NumFmt))
                dst.Style.NumberFormat.Format = kv.Value.NumFmt;
        }

        // Preserve original row highlight (or neutral if uncolored)
        if (rowHighlight != null)
        {
            ws.Range(row, layout.ColorStartCol, row, layout.ColorEndCol).Style.Fill.BackgroundColor = rowHighlight;
        }
        else if (layout.BankType == BankType.Mandiri)
        {
            ws.Range(row, layout.ColorStartCol, row, layout.ColorEndCol).Style.Fill.BackgroundColor = XLColor.White;
        }
        else
        {
            ws.Range(row, layout.ColorStartCol, row, layout.ColorEndCol).Style.Fill.PatternType = XLFillPatternValues.None;
        }

        // Re-apply canonical horizontal merges for this row
        foreach (var span in layout.RowMerges)
            ws.Range(row, span.StartCol, row, span.EndCol).Merge();
    }

    private static void UpdateRelocatedBalanceFormulas(
        IXLWorksheet ws,
        int saldoRow,
        HashSet<int> relocatedRows,
        BankLayoutInfo layout)
    {
        for (int c = 1; c <= 48; c++)
        {
            var cell = ws.Cell(saldoRow, c);
            if (!cell.HasFormula) continue;
            string f = cell.FormulaA1.Trim().TrimStart('=');
            // Only update simple valid cell references (e.g. AQ100) whose row had its Balance column moved
            var m = Regex.Match(f, @"^([A-Z]+)(\d+)$", RegexOptions.IgnoreCase);
            if (!m.Success) continue;

            string refCol = m.Groups[1].Value.ToUpperInvariant();
            int refRow = int.Parse(m.Groups[2].Value);
            if (relocatedRows.Contains(refRow) && refCol != layout.BalanceColLetter.ToUpperInvariant())
            {
                cell.FormulaA1 = $"={layout.BalanceColLetter}{refRow}";
            }
        }
    }

    private static void FlattenVerticalMergesForDeletion(
        IXLWorksheet ws,
        HashSet<int> rowsToDelete,
        HashSet<int> splitParents)
    {
        var multiRowMerges = ws.MergedRanges
            .Where(rng => rng.FirstRow().RowNumber() < rng.LastRow().RowNumber())
            .ToList();

        foreach (var rng in multiRowMerges)
        {
            int r1 = rng.FirstRow().RowNumber();
            int r2 = rng.LastRow().RowNumber();
            int c1 = rng.FirstColumn().ColumnNumber();
            int c2 = rng.LastColumn().ColumnNumber();

            bool intersects = splitParents.Contains(r1);
            if (!intersects)
            {
                for (int r = r1; r <= r2; r++)
                {
                    if (rowsToDelete.Contains(r))
                    {
                        intersects = true;
                        break;
                    }
                }
            }

            if (intersects)
            {
                rng.Unmerge();
                if (!rowsToDelete.Contains(r1) && c2 > c1)
                {
                    ws.Range(r1, c1, r1, c2).Merge();
                }
            }
        }
    }

    private static void UnmergeInsideRowBand(IXLWorksheet ws, int topRow, int bottomRow)
    {
        var toUnmerge = ws.MergedRanges
            .Where(rng => rng.FirstRow().RowNumber() <= bottomRow && rng.LastRow().RowNumber() >= topRow)
            .ToList();

        foreach (var rng in toUnmerge)
            rng.Unmerge();
    }

    private static int PrepareSheetForSort(IXLWorksheet ws, BankType bankType, BankLayoutInfo layout)
    {
        int lastUsedRow = ws.LastRowUsed()?.RowNumber() ?? 0;
        if (lastUsedRow == 0) return 0;

        // Re-locate current header, data bounds, and SALDO AKHIR row after any deletions
        int headerRow = bankType == BankType.Mandiri ? 5 : 7;
        for (int r = 1; r <= Math.Min(15, lastUsedRow); r++)
        {
            string combined = string.Join(" ",
                Enumerable.Range(1, 25)
                    .Select(c => ExcelAnalyzer.GetRawText(ws.Cell(r, c)))
                    .Where(s => !string.IsNullOrWhiteSpace(s)));
            string up = combined.ToUpperInvariant();
            if (bankType == BankType.Mandiri && (up.Contains("POSTING DATE") || (up.Contains("REMARK") && up.Contains("DEBIT"))))
            {
                headerRow = r;
                break;
            }
            if (bankType == BankType.Bri && (up.Contains("TANGGAL TRANSAKSI") || up.Contains("URAIAN TRANSAKSI")))
            {
                headerRow = r;
                break;
            }
            if (bankType == BankType.Bni && (up.Contains("POST DATE") || up.Contains("JOURNAL NO")))
            {
                headerRow = r;
                break;
            }
        }

        int? saldoRow = null;
        for (int r = lastUsedRow; r > headerRow; r--)
        {
            for (int c = 1; c <= 45; c++)
            {
                string t = ExcelAnalyzer.GetRawText(ws.Cell(r, c));
                if (!string.IsNullOrWhiteSpace(t) && t.Contains("SALDO AKHIR", StringComparison.OrdinalIgnoreCase))
                {
                    saldoRow = r;
                    break;
                }
            }
            if (saldoRow.HasValue) break;
        }

        int dataStartRow = headerRow + 1;
        int dataEndRow = saldoRow.HasValue ? saldoRow.Value - 1 : lastUsedRow;
        if (dataEndRow < dataStartRow) return 0;

        // Determine whether header row itself can safely be unmerged (so Sort with headers & Filter also work)
        bool unmergeHeaderRow = false;
        if (bankType == BankType.Bri)
        {
            unmergeHeaderRow = !string.IsNullOrWhiteSpace(ExcelAnalyzer.GetRawText(ws.Cell(headerRow, 1)));
        }
        else if (bankType == BankType.Mandiri)
        {
            // Only unmerge header if it starts at col A (keep shifted headers merged so labels stay aligned)
            unmergeHeaderRow = !string.IsNullOrWhiteSpace(ExcelAnalyzer.GetRawText(ws.Cell(headerRow, 1)));
        }

        int unmergeStart = unmergeHeaderRow ? headerRow : dataStartRow;
        var toUnmerge = ws.MergedRanges
            .Where(rng => rng.FirstRow().RowNumber() >= unmergeStart && rng.LastRow().RowNumber() <= dataEndRow)
            .ToList();

        if (toUnmerge.Count == 0)
            return 0;

        // Preserve header fill color across all cells of each header merge span before unmerging
        // so adjacent visible columns (e.g. G7, AQ7 in BRI) don't show white gaps in the header bar.
        if (unmergeHeaderRow)
        {
            foreach (var rng in toUnmerge.Where(r => r.FirstRow().RowNumber() == headerRow))
            {
                var anchor = rng.FirstCell();
                if (anchor.Style.Fill.PatternType != XLFillPatternValues.None)
                {
                    rng.Style.Fill.BackgroundColor = anchor.Style.Fill.BackgroundColor;
                }
                anchor.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
            }
        }

        // Remove all merged ranges inside the transaction band directly
        ws.MergedRanges.RemoveAll(rng =>
            rng.FirstRow().RowNumber() >= unmergeStart &&
            rng.LastRow().RowNumber() <= dataEndRow);

        // Adjust column visibility and widths so no values disappear when hidden anchor columns are unmerged
        if (bankType == BankType.Mandiri)
        {
            var widths = new Dictionary<int, double>
            {
                [1] = 20,  // A: Posting Date
                [4] = 76,  // D: Remark
                [7] = 18,  // G: Reference No
                [9] = 15,  // I: Debit
                [11] = 15, // K: Credit
                [15] = 16, // O: Balance
                [16] = 15, // P: SALDO AKHIR value
                [17] = 13  // Q: No. Voucher
            };
            for (int c = 1; c <= 17; c++)
            {
                var col = ws.Column(c);
                if (widths.TryGetValue(c, out double w))
                {
                    col.Unhide();
                    if (col.Width < w) col.Width = w;
                }
                else
                {
                    col.Hide();
                }
            }
        }
        else if (bankType == BankType.Bri)
        {
            // Detect whether Account No in row 4 sits in col F(6) or col G(7)
            int acctValCol = !ws.Cell(4, 6).IsEmpty() && ExcelAnalyzer.GetRawText(ws.Cell(4, 6)).Trim() != ":" ? 6 : 7;

            // Keep Teller Q(17) visible only if it was visible in the original sheet
            bool tellerOriginallyVisible = !ws.Column(17).IsHidden && ws.Column(17).Width >= 2;

            // If SALDO AKHIR label is in AF:AJ (cols 32..36), extend label anchor to AD(30) so it stays visible without a blank gap column
            bool keepAfVisible = false;
            if (saldoRow.HasValue)
            {
                var afCell = ws.Cell(saldoRow.Value, 32);
                if (ExcelAnalyzer.GetRawText(afCell).Contains("SALDO AKHIR", StringComparison.OrdinalIgnoreCase))
                {
                    var afMerge = ws.MergedRanges.FirstOrDefault(m => m.Contains(afCell));
                    if (afMerge != null) afMerge.Unmerge();
                    var adCell = ws.Cell(saldoRow.Value, 30);
                    adCell.Value = afCell.Value;
                    adCell.Style = afCell.Style;
                    afCell.Clear(XLClearOptions.Contents);
                    ws.Range(saldoRow.Value, 30, saldoRow.Value, 36).Merge();
                }
                else if (ExcelAnalyzer.GetRawText(ws.Cell(saldoRow.Value, 29)).Contains("SALDO AKHIR", StringComparison.OrdinalIgnoreCase))
                {
                    keepAfVisible = true;
                }
            }

            var widths = new Dictionary<int, double>
            {
                [1] = 18,         // A: Tanggal Transaksi
                [5] = 52,         // E: Uraian Transaksi
                [acctValCol] = 18,// F or G: Account No / Product / Legend
                [21] = 15,        // U: Debet
                [30] = 15,        // AD: Kredit
                [37] = 16,        // AK: Saldo
                [43] = 15,        // AQ: SALDO AKHIR value
                [44] = 13         // AR: No. Voucher
            };
            if (tellerOriginallyVisible) widths[17] = 12;
            if (keepAfVisible) widths[32] = 13;

            for (int c = 1; c <= 44; c++)
            {
                var col = ws.Column(c);
                if (widths.TryGetValue(c, out double w))
                {
                    col.Unhide();
                    if (col.Width < w) col.Width = w;
                }
                else
                {
                    col.Hide();
                }
            }

            // Ensure BRI header row text wraps cleanly inside single columns
            if (unmergeHeaderRow)
            {
                ws.Row(headerRow).Height = Math.Max(ws.Row(headerRow).Height, 30);
                foreach (int c in new[] { 1, 5, 17, 21, 30, 37, 44 })
                    ws.Cell(headerRow, c).Style.Alignment.WrapText = true;
            }
        }
        else if (bankType == BankType.Bni)
        {
            // Keep Branch(B) visible only if it was originally visible
            bool branchVisible = !ws.Column(2).IsHidden;
            var widths = new Dictionary<int, double>
            {
                [1] = 20,  // A: Post Date
                [5] = 10,  // E: Journal No
                [6] = 92,  // F: Description
                [7] = 22,  // G: Header info (: Account / Period) & Legend
                [15] = 15, // O: Amount
                [17] = 6,  // Q: Db/Cr
                [18] = 16, // R: Balance
                [22] = 15, // V: SALDO AKHIR value
                [23] = 13  // W: No. Voucher
            };
            if (branchVisible) widths[2] = 18;

            for (int c = 1; c <= 23; c++)
            {
                var col = ws.Column(c);
                if (widths.TryGetValue(c, out double w))
                {
                    col.Unhide();
                    if (col.Width < w) col.Width = w;
                }
                else
                {
                    col.Hide();
                }
            }
        }

        return toUnmerge.Count;
    }
}
