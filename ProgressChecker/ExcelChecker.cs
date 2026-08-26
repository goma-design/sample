using ClosedXML.Excel;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;

namespace ProgressChecker;

public static class ExcelChecker
{
    public static ExcelCheckResult Check(
        AppSettings settings)
    {
        using var fileStream = new FileStream(
            settings.ExcelPath,
            FileMode.Open,
            FileAccess.Read,
            FileShare.ReadWrite);

        using var workbook =
            new XLWorkbook(fileStream);

        List<IXLWorksheet> targetSheets =
            workbook.Worksheets
                .Where(sheet =>
                    settings.Scope == "All" ||
                    settings.SelectedSheets.Contains(
                        sheet.Name,
                        StringComparer.OrdinalIgnoreCase))
                .ToList();

        var result = new ExcelCheckResult
        {
            CheckedSheetCount = targetSheets.Count
        };

        foreach (IXLWorksheet sheet in targetSheets)
        {
            int lastRow =
                sheet.LastRowUsed()?.RowNumber() ?? 0;

            for (int rowNumber = 1;
                 rowNumber <= lastRow;
                 rowNumber++)
            {
                IXLCell dateCell =
                    sheet.Cell(rowNumber, 2);

                if (!TryReadDate(
                        dateCell,
                        out DateTime inputDate))
                {
                    continue;
                }

                string status =
                    ReadCellText(
                        sheet.Cell(rowNumber, 9));

                if (IsCompleted(status))
                {
                    continue;
                }

                int elapsedDays =
                    (DateTime.Today -
                     inputDate.Date).Days;

                if (elapsedDays < settings.Days)
                {
                    continue;
                }

                string summary =
                    BuildSummary(
                        sheet,
                        rowNumber);

                result.OverdueItems.Add(
                    new OverdueItem
                    {
                        SheetName = sheet.Name,
                        RowNumber = rowNumber,
                        InputDate = inputDate.Date,
                        ElapsedDays = elapsedDays,
                        Status =
                            string.IsNullOrWhiteSpace(status)
                                ? "未入力"
                                : status,
                        Summary = summary
                    });
            }
        }

        return result;
    }

    private static bool TryReadDate(
        IXLCell cell,
        out DateTime date)
    {
        if (cell.TryGetValue<DateTime>(
                out DateTime excelDate))
        {
            date = excelDate;
            return true;
        }

        string text =
            ReadCellText(cell);

        if (DateTime.TryParse(
                text,
                CultureInfo.CurrentCulture,
                DateTimeStyles.None,
                out DateTime parsedDate))
        {
            date = parsedDate;
            return true;
        }

        date = default;
        return false;
    }

    private static bool IsCompleted(
        string status)
    {
        return string.Equals(
            status.Trim(),
            "完了",
            StringComparison.OrdinalIgnoreCase);
    }

    private static string BuildSummary(
        IXLWorksheet sheet,
        int rowNumber)
    {
        List<string> details =
            Enumerable.Range(3, 6)
                .Select(columnNumber =>
                    ReadCellText(
                        sheet.Cell(
                            rowNumber,
                            columnNumber)))
                .Where(text =>
                    !string.IsNullOrWhiteSpace(text))
                .ToList();

        return details.Count == 0
            ? "詳細なし"
            : string.Join(" / ", details);
    }

    private static string ReadCellText(
        IXLCell cell)
    {
        try
        {
            return cell.GetString().Trim();
        }
        catch
        {
            return string.Empty;
        }
    }
}

public sealed class ExcelCheckResult
{
    public int CheckedSheetCount { get; init; }

    public List<OverdueItem> OverdueItems { get; } =
        new();
}

public sealed class OverdueItem
{
    public string SheetName { get; init; } = "";

    public int RowNumber { get; init; }

    public DateTime InputDate { get; init; }

    public int ElapsedDays { get; init; }

    public string Status { get; init; } = "";

    public string Summary { get; init; } = "";
}