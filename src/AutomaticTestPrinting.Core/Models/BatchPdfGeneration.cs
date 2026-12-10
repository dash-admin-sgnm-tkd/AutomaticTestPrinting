namespace AutomaticTestPrinting.Core.Models;

public sealed record GeneratedReportTest(string SourceReportPath, ExcelPdfGenerationResult Pdf, GeneratedTestDetails? Details = null);

public sealed record GeneratedTestDetails(string StudentName, string MaterialName, string Range, int QuestionCount, int TestNumber, bool IsStageTest = false);

public sealed record ReportBatchPdfGenerationResult(string PrintPdfPath, int TestCount, int ReportCount);

public sealed record BatchPdfGenerationResult(
    string ProblemPdfPath,
    string? AnswerPdfPath,
    int TestCount);
