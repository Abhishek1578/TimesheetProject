using System.Globalization;
using ClosedXML.Excel;
using Microsoft.Extensions.Options;
using TimesheetProject.Models;

namespace TimesheetProject.Services;

/// <summary>
/// Builds the formatted Excel (.xlsx) timesheet matching the template layout using ClosedXML.
/// </summary>
public sealed class ExcelBuilderService
{
    private const int TotalColumns = 11;
    private const int HeaderRowIndex = 5;
    private const int FirstDataRowIndex = 6;

    private static readonly string[] Headers =
    [
        "Sr. No",
        "Date",
        "Day",
        "Intake ID / CR No.",
        "Work on CR/ Intake ID description details",
        "Application Name",
        "Future Benefit",
        "In Time",
        "Out Time",
        "Hours (HH:MM)",
        "Task"
    ];

    private static readonly double[] ColumnWidths =
    [
        8,   // Sr. No
        13,  // Date
        13,  // Day
        18,  // Intake ID / CR No.
        42,  // Work on CR/ Intake ID description details
        18,  // Application Name
        24,  // Future Benefit
        11,  // In Time
        15,  // Out Time
        15,  // Hours (HH:MM)
        38   // Task
    ];

    private readonly TimesheetDefaults _defaults;

    public ExcelBuilderService(IOptions<TimesheetDefaults> defaults)
    {
        _defaults = defaults.Value;
    }

    public byte[] Build(ParsedTimesheetData data, IReadOnlyDictionary<string, string> leaveReasons)
    {
        using var workbook = new XLWorkbook();
        var worksheet = workbook.Worksheets.Add($"{data.MonthAbbreviation} {data.Year}");

        WriteMetadataRows(worksheet, data.ResourceName);
        WriteHeaderRow(worksheet);

        var inTime = ParseTime(_defaults.InTime);
        var outTime = ParseTime(_defaults.OutTime);
        var daysInMonth = DateTime.DaysInMonth(data.Year, data.Month);
        var lastDataRow = FirstDataRowIndex + daysInMonth - 1;

        for (var day = 1; day <= daysInMonth; day++)
        {
            var date = new DateOnly(data.Year, data.Month, day);
            var rowIndex = FirstDataRowIndex + day - 1;
            WriteCalendarDayRow(
                worksheet,
                rowIndex,
                day,
                date,
                data.HoursByDate,
                data.TasksByDate,
                leaveReasons,
                inTime,
                outTime);
        }

        WriteSummaryRows(worksheet, lastDataRow, data.WeekdayGaps.Count);
        ApplyTableBordersAndWidths(worksheet, lastDataRow + 2);

        using var stream = new MemoryStream();
        workbook.SaveAs(stream);
        return stream.ToArray();
    }

    private void WriteMetadataRows(IXLWorksheet worksheet, string resourceName)
    {
        worksheet.Cell(1, 1).Value = "Resource Name:";
        worksheet.Cell(1, 2).Value = resourceName;

        worksheet.Cell(2, 1).Value = "Project Name:";
        worksheet.Cell(2, 2).Value = _defaults.ProjectName;

        worksheet.Cell(3, 1).Value = "Project Category:";
        worksheet.Cell(3, 2).Value = _defaults.Category;

        var labelRange = worksheet.Range(1, 1, 3, 1);
        labelRange.Style.Font.Bold = true;

        var metaRange = worksheet.Range(1, 1, 3, 2);
        metaRange.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
        metaRange.Style.Border.InsideBorder = XLBorderStyleValues.Thin;
    }

    private static void WriteHeaderRow(IXLWorksheet worksheet)
    {
        for (var col = 1; col <= TotalColumns; col++)
        {
            worksheet.Cell(HeaderRowIndex, col).Value = Headers[col - 1];
        }

        var headerRange = worksheet.Range(HeaderRowIndex, 1, HeaderRowIndex, TotalColumns);
        headerRange.Style.Font.Bold = true;
        headerRange.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
        headerRange.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;
        headerRange.Style.Alignment.WrapText = true;
        headerRange.Style.Fill.BackgroundColor = XLColor.FromHtml("#D9E1F2");
        worksheet.Row(HeaderRowIndex).Height = 28;
    }

    private void WriteCalendarDayRow(
        IXLWorksheet worksheet,
        int rowIndex,
        int srNo,
        DateOnly date,
        IReadOnlyDictionary<DateOnly, decimal> hoursByDate,
        IReadOnlyDictionary<DateOnly, string> tasksByDate,
        IReadOnlyDictionary<string, string> leaveReasons,
        TimeSpan inTime,
        TimeSpan outTime)
    {
        var srCell = worksheet.Cell(rowIndex, 1);
        srCell.Value = srNo;
        srCell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        var dateCell = worksheet.Cell(rowIndex, 2);
        dateCell.Value = date.ToDateTime(TimeOnly.MinValue);
        dateCell.Style.DateFormat.Format = "d-mmm-yy";
        dateCell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        worksheet.Cell(rowIndex, 3).Value = date.ToString("dddd", CultureInfo.InvariantCulture);

        var isWeekend = date.DayOfWeek is DayOfWeek.Saturday or DayOfWeek.Sunday;
        if (isWeekend)
        {
            worksheet.Cell(rowIndex, 5).Value = "WEEKEND";
            worksheet.Range(rowIndex, 1, rowIndex, TotalColumns).Style.Fill.BackgroundColor =
                XLColor.FromHtml("#FFFF00");
            return;
        }

        hoursByDate.TryGetValue(date, out var regHours);
        if (regHours <= 0m)
        {
            var isoDate = date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
            var reason = leaveReasons.TryGetValue(isoDate, out var typedReason) &&
                         !string.IsNullOrWhiteSpace(typedReason)
                ? typedReason.Trim()
                : "Leave";

            worksheet.Cell(rowIndex, 5).Value = reason;
            worksheet.Range(rowIndex, 1, rowIndex, TotalColumns).Style.Fill.BackgroundColor =
                XLColor.FromHtml("#FF0000");
            return;
        }

        var intakeCell = worksheet.Cell(rowIndex, 4);
        intakeCell.Value = _defaults.IntakeId;
        intakeCell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        worksheet.Cell(rowIndex, 5).Value = _defaults.WorkDescription;
        worksheet.Cell(rowIndex, 6).Value = _defaults.ApplicationName;
        worksheet.Cell(rowIndex, 7).Value = _defaults.FutureBenefit;

        var inCell = worksheet.Cell(rowIndex, 8);
        inCell.Value = inTime;
        inCell.Style.NumberFormat.Format = "hh:mm";
        inCell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        var outCell = worksheet.Cell(rowIndex, 9);
        outCell.Value = outTime;
        outCell.Style.NumberFormat.Format = "hh:mm";
        outCell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        var hoursCell = worksheet.Cell(rowIndex, 10);
        hoursCell.Value = TimeSpan.FromHours((double)regHours);
        hoursCell.Style.NumberFormat.Format = "[h]:mm";
        hoursCell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        if (tasksByDate.TryGetValue(date, out var taskText) && !string.IsNullOrWhiteSpace(taskText))
        {
            var taskCell = worksheet.Cell(rowIndex, 11);
            taskCell.Value = taskText;
            taskCell.Style.Alignment.WrapText = true;
        }
    }

    private static void WriteSummaryRows(IXLWorksheet worksheet, int lastDataRow, int leaveCount)
    {
        var totalRow = lastDataRow + 1;

        var totalLabelCell = worksheet.Cell(totalRow, 9);
        totalLabelCell.Value = "TOTAL:";
        totalLabelCell.Style.Font.Bold = true;
        totalLabelCell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Right;

        var totalCell = worksheet.Cell(totalRow, 10);
        totalCell.FormulaA1 = $"SUM(J{FirstDataRowIndex}:J{lastDataRow})";
        totalCell.Style.Font.Bold = true;
        totalCell.Style.NumberFormat.Format = "[h]:mm";
        totalCell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        worksheet.Range(totalRow, 1, totalRow, TotalColumns).Style.Fill.BackgroundColor =
            XLColor.FromHtml("#F2F2F2");

        var leavesRow = lastDataRow + 2;

        var leavesLabelCell = worksheet.Cell(leavesRow, 9);
        leavesLabelCell.Value = "No Of Leaves:";
        leavesLabelCell.Style.Font.Bold = true;
        leavesLabelCell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Right;

        var leavesValueCell = worksheet.Cell(leavesRow, 10);
        leavesValueCell.Value = leaveCount;
        leavesValueCell.Style.Font.Bold = true;
        leavesValueCell.Style.NumberFormat.Format = "0";
        leavesValueCell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

        worksheet.Range(leavesRow, 1, leavesRow, TotalColumns).Style.Fill.BackgroundColor =
            XLColor.FromHtml("#F2F2F2");
    }

    private static void ApplyTableBordersAndWidths(IXLWorksheet worksheet, int lastTableRow)
    {
        var tableRange = worksheet.Range(HeaderRowIndex, 1, lastTableRow, TotalColumns);
        tableRange.Style.Border.OutsideBorder = XLBorderStyleValues.Thin;
        tableRange.Style.Border.InsideBorder = XLBorderStyleValues.Thin;
        tableRange.Style.Alignment.Vertical = XLAlignmentVerticalValues.Center;

        for (var col = 1; col <= TotalColumns; col++)
        {
            worksheet.Column(col).Width = ColumnWidths[col - 1];
        }
    }

    private static TimeSpan ParseTime(string value)
    {
        if (TimeSpan.TryParseExact(value, "hh\\:mm", CultureInfo.InvariantCulture, out var parsed) ||
            TimeSpan.TryParse(value, CultureInfo.InvariantCulture, out parsed))
        {
            return parsed;
        }

        throw new InvalidDataException($"Invalid time setting '{value}' in TimesheetDefaults.");
    }
}
