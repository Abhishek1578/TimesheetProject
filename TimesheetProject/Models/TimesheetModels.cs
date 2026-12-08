namespace TimesheetProject.Models;

/// <summary>
/// Hardcoded default values loaded from the "TimesheetDefaults" section of appsettings.json.
/// </summary>
public sealed class TimesheetDefaults
{
    public const string SectionName = "TimesheetDefaults";

    public string ProjectName { get; set; } = "Riscovery";
    public string Category { get; set; } = "MUTUAL_FUNDS";
    public string WorkDescription { get; set; } = "Development";
    public string ApplicationName { get; set; } = "Riscovery";
    public string FutureBenefit { get; set; } = "Efficiency improvement";
    public string InTime { get; set; } = "09:00";
    public string OutTime { get; set; } = "18:00";
    public string IntakeId { get; set; } = "NA";
}

/// <summary>
/// Represents a weekday within the timesheet month that has no logged regular hours.
/// </summary>
public sealed record WeekdayGapDto(
    string Date,
    string DisplayDate,
    string Day,
    string DefaultReason);

/// <summary>
/// Holds the parsed summary from an uploaded portal timesheet CSV.
/// </summary>
public sealed record ParsedTimesheetData(
    string ResourceName,
    int Year,
    int Month,
    string MonthAbbreviation,
    IReadOnlyDictionary<DateOnly, decimal> HoursByDate,
    IReadOnlyDictionary<DateOnly, string> TasksByDate,
    IReadOnlyList<WeekdayGapDto> WeekdayGaps);
