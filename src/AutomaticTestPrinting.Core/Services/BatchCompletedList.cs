using System.Globalization;
using AutomaticTestPrinting.Core.Models;

namespace AutomaticTestPrinting.Core.Services;

public static class BatchCompletedList
{
    public static IReadOnlyList<BatchUnprocessedEntry> CreateEntries(IReadOnlyList<GeneratedReportTest> generatedTests) =>
        generatedTests.Select(test => new BatchUnprocessedEntry("作成済み", test.Details?.StudentName ?? "（氏名未取得）",
            Path.GetFileName(test.SourceReportPath), test.Details?.TestNumber,
            test.Details?.MaterialName ?? Path.GetFileNameWithoutExtension(test.Pdf.ProblemPdfPath),
            test.Details?.Range ?? "", test.Details?.QuestionCount.ToString(CultureInfo.CurrentCulture) ?? "",
            test.Pdf.AnswerPdfPath is not null ? "問題・解答" : test.Details?.IsStageTest == true ? "問題・解答一体（段階突破）" : "問題のみ（解答PDFなし）",
            test.SourceReportPath)).ToArray();
}
