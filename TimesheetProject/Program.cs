using System.Text.Json;
using Microsoft.AspNetCore.Mvc;
using TimesheetProject.Models;
using TimesheetProject.Services;

var builder = WebApplication.CreateBuilder(args);

builder.Services.Configure<TimesheetDefaults>(
    builder.Configuration.GetSection(TimesheetDefaults.SectionName));

builder.Services.AddSingleton<CsvReaderService>();
builder.Services.AddSingleton<ExcelBuilderService>();

var app = builder.Build();

app.UseDefaultFiles();
app.UseStaticFiles();

app.MapPost("/upload", (IFormFile? file, CsvReaderService csvReader) =>
{
    if (file is null || file.Length == 0)
    {
        return Results.BadRequest(new { error = "Please select a non-empty CSV file." });
    }

    try
    {
        using var stream = file.OpenReadStream();
        var parsed = csvReader.Parse(stream);
        var fileName = $"Timesheet_{parsed.MonthAbbreviation}_{parsed.Year}.xlsx";

        return Results.Ok(new
        {
            resourceName = parsed.ResourceName,
            month = parsed.MonthAbbreviation,
            year = parsed.Year,
            fileName,
            gaps = parsed.WeekdayGaps
        });
    }
    catch (InvalidDataException ex)
    {
        return Results.BadRequest(new { error = ex.Message });
    }
}).DisableAntiforgery();

app.MapPost("/generate", (
    IFormFile? file,
    [FromForm] string? reasonsJson,
    CsvReaderService csvReader,
    ExcelBuilderService excelBuilder) =>
{
    if (file is null || file.Length == 0)
    {
        return Results.BadRequest(new { error = "Please select a non-empty CSV file." });
    }

    try
    {
        var reasons = string.IsNullOrWhiteSpace(reasonsJson)
            ? new Dictionary<string, string>()
            : JsonSerializer.Deserialize<Dictionary<string, string>>(reasonsJson)
              ?? new Dictionary<string, string>();

        using var stream = file.OpenReadStream();
        var parsed = csvReader.Parse(stream);
        var workbookBytes = excelBuilder.Build(parsed, reasons);
        var fileName = $"Timesheet_{parsed.MonthAbbreviation}_{parsed.Year}.xlsx";

        return Results.File(
            workbookBytes,
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            fileName);
    }
    catch (Exception ex) when (ex is InvalidDataException or JsonException)
    {
        return Results.BadRequest(new { error = ex.Message });
    }
}).DisableAntiforgery();

app.Run();
