using AutomaticTestPrinting.App.Models;
using AutomaticTestPrinting.Core.Models;

namespace AutomaticTestPrinting.App.Services;

public static class BatchUnprocessedCollector
{
    public static List<BatchUnprocessedEntry> Collect(IEnumerable<RecognitionResultItem> recognitionResults, IEnumerable<ReportFile> reports)
    {
        var results = recognitionResults.ToArray();
        var entries = new List<BatchUnprocessedEntry>();
        foreach (var result in results)
        {
            if (result.HasError)
            {
                Add("読み取り失敗", null, "レポート全体", "", "", result.NormalTestSummary);
                continue;
            }
            if (!result.IsIncluded)
            {
                if (result.Requests.Count == 0) Add("スキップ", null, "レポート全体", "", "", "レポート単位でスキップ");
                else foreach (var request in result.Requests) AddRequest(request, "スキップ", "レポート単位でスキップ");
                if (HasUnconfirmedStage()) Add("スキップ", null, "段階突破テスト", "", "", "レポート単位でスキップ / " + result.StageTestSummary);
                continue;
            }
            foreach (var request in result.Requests.Where(request => !request.IsIncluded || !request.IsValid))
                AddRequest(request, request.PolicyExclusionReason is not null ? "対象外科目" : request.IsIncluded ? "未処理" : "スキップ",
                    request.PolicyExclusionReason ?? (request.IsValid ? "手動でスキップ" : request.ValidationMessage));
            if (result.HasReadingWarning)
                Add("読み取り要確認", null, "通常テスト依頼欄", "", "", result.NormalTestReadWarning);
            else if (result.Requests.Count == 0)
                Add("依頼なし・要確認", null, "通常テスト依頼欄", "", "", result.NormalTestSummary);
            if (HasUnconfirmedStage())
                Add("段階突破 要確認", null, "段階突破テスト", "", "", result.StageTestSummary);

            bool HasUnconfirmedStage() => result.ShowStageTestSummary &&
                (result.StageTestSummary.StartsWith("段階突破：", StringComparison.Ordinal) ||
                 result.StageTestSummary.StartsWith("段階突破テストの依頼欄あり", StringComparison.Ordinal));

            void AddRequest(EditableTestRequestItem request, string status, string reason) =>
                Add(status, request.DisplayNumber, request.MaterialName.Trim(),
                    $"{request.StartNumber.Trim()}-{request.EndNumber.Trim()}", request.QuestionCount.Trim(), reason);
            void Add(string status, int? number, string material, string range, string count, string reason) =>
                entries.Add(new(status, result.StudentName.Trim(), result.FileName, number, material, range, count, reason, result.SourcePath));
        }
        var recognized = results.Select(result => result.SourcePath).ToHashSet(StringComparer.OrdinalIgnoreCase);
        entries.AddRange(reports.Where(report => !recognized.Contains(report.FullPath)).Select(report =>
            new BatchUnprocessedEntry("未読取", "（氏名未取得）", report.FileName, null, "レポート全体", "", "",
                "レポートの読み取りが行われていません。読み取り後に依頼内容を確認してください。", report.FullPath)));
        return entries;
    }
}
