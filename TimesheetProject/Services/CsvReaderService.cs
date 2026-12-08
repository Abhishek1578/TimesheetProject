using System.Globalization;
using CsvHelper;
using TimesheetProject.Models;

namespace TimesheetProject.Services;

/// <summary>
/// Parses company portal timesheet CSV files using CsvHelper.
/// </summary>
public sealed class CsvReaderService
{
    private static readonly string[] DateFormats = ["dd MMM yyyy", "d MMM yyyy"];

    private static readonly CsvReaderOptions ReaderOptions = CsvReaderOptions.Default with
    {
        HasHeader = true,
        TrimWhitespace = true,
        AllowLineBreaksInQuotes = true,
        MissingField = CsvMissingFieldHandling.ReturnEmpty,
        NormalizeHeaderName = name => name.Trim().ToUpperInvariant()
    };

    public ParsedTimesheetData Parse(Stream csvStream)
    {
        using var csv = CsvReader.Create(csvStream, ReaderOptions, leaveOpen: true);

        csv.ReadHeader();
        if (csv.Headers.Count == 0)
        {
            throw new InvalidDataException("The uploaded CSV file is empty or missing a header row.");
        }

        var headerSet = ValidateRequiredHeaders(csv.Headers);
        var hasAssigComments = headerSet.Contains("ASSIG_COMMENTS");
        var hasTaskColumn = headerSet.Contains("TASK");

        string? resourceName = null;
        int? targetYear = null;
        int? targetMonth = null;
        var hoursByDate = new Dictionary<DateOnly, decimal>();
        var taskPartsByDate = new Dictionary<DateOnly, List<string>>();

        while (csv.Read())
        {
            var dateText = csv.GetString("DATE").Trim();
            if (string.IsNullOrWhiteSpace(dateText))
            {
                // Skip summary/total rows at the bottom that have no DATE.
                continue;
            }

            if (!DateOnly.TryParseExact(
                    dateText,
                    DateFormats,
                    CultureInfo.InvariantCulture,
                    DateTimeStyles.AllowWhiteSpaces,
                    out var date))
            {
                throw new InvalidDataException($"Invalid DATE value '{dateText}'. Expected format like '02 Nov 2026'.");
            }

            targetYear ??= date.Year;
            targetMonth ??= date.Month;

            var nameText = csv.GetString("NAME").Trim();
            if (string.IsNullOrWhiteSpace(resourceName) && !string.IsNullOrWhiteSpace(nameText))
            {
                resourceName = nameText;
            }

            var regHoursText = csv.GetString("REG_HRS").Trim();
            var hours = ParseHours(regHoursText);

            hoursByDate[date] = hoursByDate.GetValueOrDefault(date) + hours;

            var taskText = ReadTaskText(csv, hasTaskColumn, hasAssigComments);
            if (!string.IsNullOrWhiteSpace(taskText))
            {
                if (!taskPartsByDate.TryGetValue(date, out var parts))
                {
                    parts = [];
                    taskPartsByDate[date] = parts;
                }

                if (!parts.Contains(taskText, StringComparer.Ordinal))
                {
                    parts.Add(taskText);
                }
            }
        }

        if (targetYear is null || targetMonth is null)
        {
            throw new InvalidDataException("No valid dated rows were found in the CSV file.");
        }

        var year = targetYear.Value;
        var month = targetMonth.Value;
        var monthAbbreviation = new DateOnly(year, month, 1).ToString("MMM", CultureInfo.InvariantCulture);

        var tasksByDate = taskPartsByDate.ToDictionary(
            kvp => kvp.Key,
            kvp => string.Join("\n", kvp.Value));

        var weekdayGaps = BuildWeekdayGaps(year, month, hoursByDate);

        return new ParsedTimesheetData(
            ResourceName: string.IsNullOrWhiteSpace(resourceName) ? "Unknown" : resourceName,
            Year: year,
            Month: month,
            MonthAbbreviation: monthAbbreviation,
            HoursByDate: hoursByDate,
            TasksByDate: tasksByDate,
            WeekdayGaps: weekdayGaps);
    }

    private static HashSet<string> ValidateRequiredHeaders(IReadOnlyList<string> headers)
    {
        var headerSet = new HashSet<string>(
            headers.Select(h => h.Trim().ToUpperInvariant()),
            StringComparer.OrdinalIgnoreCase);

        string[] required = ["NAME", "DATE", "REG_HRS"];
        var missing = required.Where(r => !headerSet.Contains(r)).ToArray();

        if (missing.Length > 0)
        {
            throw new InvalidDataException($"CSV is missing required column(s): {string.Join(", ", missing)}.");
        }

        return headerSet;
    }

    private static string ReadTaskText(CsvReader csv, bool hasTaskColumn, bool hasAssigComments)
    {
        if (hasTaskColumn)
        {
            var taskVal = NormalizeMultiline(csv.GetString("TASK"));
            if (!string.IsNullOrWhiteSpace(taskVal))
            {
                return taskVal;
            }
        }

        if (hasAssigComments)
        {
            var commentsVal = NormalizeMultiline(csv.GetString("ASSIG_COMMENTS"));
            if (!string.IsNullOrWhiteSpace(commentsVal))
            {
                return commentsVal;
            }
        }

        return string.Empty;
    }

    private static string NormalizeMultiline(string value)
    {
        return value.Replace("\r\n", "\n").Trim();
    }

    private static decimal ParseHours(string? regHoursText)
    {
        if (string.IsNullOrWhiteSpace(regHoursText))
        {
            return 0m;
        }

        if (decimal.TryParse(regHoursText, NumberStyles.Number, CultureInfo.InvariantCulture, out var decimalHours))
        {
            return decimalHours;
        }

        if (TimeSpan.TryParse(regHoursText, CultureInfo.InvariantCulture, out var timeSpanHours))
        {
            return (decimal)timeSpanHours.TotalHours;
        }

        throw new InvalidDataException($"Invalid REG_HRS value '{regHoursText}'.");
    }

    private static List<WeekdayGapDto> BuildWeekdayGaps(
        int year,
        int month,
        IReadOnlyDictionary<DateOnly, decimal> hoursByDate)
    {
        var gaps = new List<WeekdayGapDto>();
        var daysInMonth = DateTime.DaysInMonth(year, month);

        for (var day = 1; day <= daysInMonth; day++)
        {
            var date = new DateOnly(year, month, day);
            if (date.DayOfWeek is DayOfWeek.Saturday or DayOfWeek.Sunday)
            {
                continue;
            }

            if (!hoursByDate.TryGetValue(date, out var hours) || hours <= 0m)
            {
                gaps.Add(new WeekdayGapDto(
                    Date: date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture),
                    DisplayDate: date.ToString("d-MMM-yy", CultureInfo.InvariantCulture),
                    Day: date.ToString("dddd", CultureInfo.InvariantCulture),
                    DefaultReason: "Leave"));
            }
        }

        return gaps;
    }
}
