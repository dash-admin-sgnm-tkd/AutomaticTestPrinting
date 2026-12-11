namespace AutomaticTestPrinting.Core.Models;

public sealed record RecognizedReport(
    string SourcePath,
    string StudentName,
    string NormalTestSummary,
    string StageTestSummary,
    IReadOnlyList<RecognizedReportPage> Pages,
    IReadOnlyList<NormalTestRequestCandidate>? NormalTestRequests = null,
    NormalTestRequestCandidate? StageTestRequest = null,
    string NormalTestReadWarning = "",
    IReadOnlyList<NormalTestRequestCandidate>? StageTestRequests = null,
    string? SourceUrl = null,
    string TeacherName = "", DateOnly? LessonDate = null)
{
    public string FileName => Path.GetFileName(SourcePath);

    public string OrientationSummary => SourceUrl is not null ? "Manabie画面から直接取得（生徒名は特訓名から取得・内容確認）" : string.Join("／", Pages.Select(page => page.ExtractionMethod).Distinct()) + "：" + (Pages.Any(page => page.RotationDegrees == 180)
        ? "上下逆のページを自動補正しました"
        : "向きの補正はありません");

    public IReadOnlyList<NormalTestRequestCandidate> TestRequests => StageTestRequests is not null ? [.. NormalTestRequests ?? [], .. StageTestRequests] : StageTestRequest is null
        ? NormalTestRequests ?? []
        : [.. NormalTestRequests ?? [], StageTestRequest];
}

public sealed record NormalTestRequestCandidate(
    string MaterialName,
    string Range,
    int QuestionCount,
    int PageNumber,
    bool RequiresReview,
    string Subject = "",
    string RequestDetails = "",
    string MaterialNotes = "", bool PrintEntirePdfRange = false, bool UsePdfPageCount = false);

public sealed record RecognizedReportPage(
    int PageNumber,
    int RotationDegrees,
    string Text,
    int PixelWidth = 0,
    int PixelHeight = 0,
    IReadOnlyList<RecognizedWord>? Words = null,
    string ExtractionMethod = "OCR",
    IReadOnlyList<RecognizedTableLine>? TableLines = null)
{
    public IReadOnlyList<RecognizedWord> RecognizedWords => Words ?? [];
}

public sealed record RecognizedTableLine(double X1, double Y1, double X2, double Y2);

public sealed record RecognizedWord(
    string Text,
    double Left,
    double Top,
    double Width,
    double Height,
    int LineIndex)
{
    public double CenterX => Left + (Width / 2);

    public double CenterY => Top + (Height / 2);
}
