namespace AutomaticTestPrinting.Core.Models;

public sealed record BatchUnprocessedEntry(
    string Status,
    string StudentName,
    string ReportFileName,
    int? TestNumber,
    string MaterialName,
    string Range,
    string QuestionCount,
    string Reason,
    string SourceReportPath = "");

public sealed record BatchUnprocessedLine(string Text, bool Emphasis = false);
