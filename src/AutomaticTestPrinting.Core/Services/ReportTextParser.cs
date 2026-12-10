using System.Text.RegularExpressions;
using AutomaticTestPrinting.Core.Models;

namespace AutomaticTestPrinting.Core.Services;

public static partial class ReportTextParser
{
    public static RecognizedReport Parse(
        string sourcePath,
        IReadOnlyList<RecognizedReportPage> pages)
    {
        var text = string.Join(Environment.NewLine, pages.Select(page => page.Text));
        var testRequests = ConfirmedReportInstructions.Apply(sourcePath, ReportTableExtractor.ExtractNormalTestRequests(pages));
        return new RecognizedReport(
            sourcePath,
            FindStudentName(text),
            FindNormalTestSummary(pages, testRequests),
            FindStageTestSummary(text),
            pages,
            testRequests,
            FindStageTestRequest(pages),
            testRequests.Count == 0 && ReportTableExtractor.HasUnparsedRequestCells(pages)
                ? "依頼欄がありますが、通常テストを読み取れませんでした（0件）。依頼なしとは判断せず、原本を確認してください。" : string.Empty);
    }

    private static string FindStudentName(string text)
    {
        var match = StudentNameRegex().Match(Compact(text));
        return match.Success ? match.Groups[1].Value.Trim() : "氏名を確認してください";
    }

    private static string FindNormalTestSummary(
        IReadOnlyList<RecognizedReportPage> pages,
        IReadOnlyList<NormalTestRequestCandidate> requests)
    {
        var targetPage = pages.LastOrDefault(page =>
            Compact(page.Text).Contains("次回までの宿題", StringComparison.Ordinal));
        var compact = Compact(targetPage?.Text ?? string.Join(' ', pages.Select(page => page.Text)));
        if (!compact.Contains("テスト作成依頼", StringComparison.Ordinal))
        {
            return "通常テストの依頼欄を確認できませんでした";
        }

        if (requests.Count > 0)
        {
            return $"通常テスト候補：{requests.Count}件（原本確認）";
        }

        return pages.Any(page => page.RecognizedWords.Count > 0)
            ? "要確認：依頼欄がありますが通常テストは0件です（原本確認）"
            : "依頼欄あり（問題数は画面で確認してください）";
    }

    private static string FindStageTestSummary(string text)
    {
        var compact = Compact(text);
        var marker = compact.LastIndexOf("次回の内容", StringComparison.Ordinal);
        if (marker < 0)
        {
            return compact.Contains("段階突破", StringComparison.Ordinal)
                ? "段階突破の記載あり（内容を確認してください）"
                : "段階突破テストの依頼なし";
        }

        var section = compact[marker..];
        var table = StageTableRequestRegex().Match(section);
        if (table.Success)
            return $"段階突破：{table.Groups["subject"].Value}・{table.Groups["year"].Value}年度・第{table.Groups["round"].Value}回";
        var subject = StageSubjectRegex().Match(section);
        var details = StageDetailsRegex().Matches(section).LastOrDefault();
        if (!subject.Success || details is null)
        {
            return "段階突破テストの依頼欄あり（内容を確認してください）";
        }

        return $"段階突破：{subject.Groups[1].Value}・{details.Groups[1].Value}年度・第{details.Groups[3].Value}回";
    }

    private static string Compact(string value) =>
        WhitespaceRegex().Replace(value.Replace('：', ':').Replace('．', '.'), string.Empty);

    private static NormalTestRequestCandidate? FindStageTestRequest(IReadOnlyList<RecognizedReportPage> pages)
    {
        var page = pages.LastOrDefault(candidate => Compact(candidate.Text).Contains("次回の内容", StringComparison.Ordinal));
        if (page is null) return null;
        var text = Compact(page.Text);
        if (!text.Contains("段階突破", StringComparison.Ordinal)) return null;
        var section = text[text.LastIndexOf("次回の内容", StringComparison.Ordinal)..];
        var table = StageTableRequestRegex().Match(section);
        if (table.Success)
            return new NormalTestRequestCandidate(
                $"段階突破 {table.Groups["subject"].Value} {table.Groups["year"].Value}年度 {table.Groups["level"].Value} 第{table.Groups["round"].Value}回",
                "1-1", 1, page.PageNumber, RequiresReview: true);
        var subject = StageSubjectRegex().Match(section);
        var details = StageDetailsRegex().Matches(section).LastOrDefault();
        if (!subject.Success || details is null) return null;
        // Treat a stage test as one whole-file item. All identifying dimensions remain in the catalog key.
        return new NormalTestRequestCandidate(
            $"段階突破 {subject.Groups[1].Value} {details.Groups[1].Value}年度 {details.Groups[2].Value} 第{details.Groups[3].Value}回",
            "1-1", 1, page.PageNumber, RequiresReview: true);
    }

    [GeneratedRegex(@"生徒名[:.]?(.+?)(?=(?:教務チェック|講師名|20\d{2}年|通常特訓|科目名|$))")]
    private static partial Regex StudentNameRegex();

    [GeneratedRegex(@"科目(.+?)(?=(?:得点|年度))")]
    private static partial Regex StageSubjectRegex();

    [GeneratedRegex(@"(?:年度)?(20\d{2})(?:年度)?段階(.+?)回(\d{1,2})")]
    private static partial Regex StageDetailsRegex();

    [GeneratedRegex(@"次回の内容科目段階年度回(?<subject>国語\((?:現代文|古文|漢文)\)|現代文|古文|漢文|英語|数学|物理|化学|生物|日本史|世界史|政治経済|地理|地学)(?<level>地方国公立|国公立|日大|MARCH|早慶|東大)(?<year>20\d{2})(?<round>\d{1,2})(?:$|[^\d])")]
    private static partial Regex StageTableRequestRegex();

    [GeneratedRegex(@"\s+")]
    private static partial Regex WhitespaceRegex();
}
