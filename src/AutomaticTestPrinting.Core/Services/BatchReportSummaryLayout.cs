using AutomaticTestPrinting.Core.Models;

namespace AutomaticTestPrinting.Core.Services;

public sealed record BatchReportSummaryGroup(string SourceReportPath, string StudentName, string ReportFileName,
    IReadOnlyList<BatchUnprocessedEntry> Completed, IReadOnlyList<BatchUnprocessedEntry> Pending);

public static class BatchReportSummaryLayout
{
    public static IReadOnlyList<BatchReportSummaryGroup> CreateGroups(IReadOnlyList<GeneratedReportTest> successes,
        IReadOnlyList<BatchUnprocessedEntry> pending, IReadOnlyList<string>? reportOrder = null)
    {
        var completed = BatchCompletedList.CreateEntries(successes);
        var groups = new Dictionary<string, List<(BatchUnprocessedEntry Entry, bool Completed)>>(StringComparer.OrdinalIgnoreCase);
        foreach (var path in reportOrder ?? []) groups.TryAdd(Normalize(path), []);
        foreach (var entry in completed) Add(entry, true);
        foreach (var entry in pending) Add(entry, false);
        return groups.Select(pair =>
        {
            var first = pair.Value.FirstOrDefault().Entry;
            return new BatchReportSummaryGroup(first?.SourceReportPath ?? pair.Key, first?.StudentName ?? "（氏名未取得）",
                first?.ReportFileName ?? Path.GetFileName(pair.Key),
                pair.Value.Where(value => value.Completed).Select(value => value.Entry).ToArray(),
                pair.Value.Where(value => !value.Completed).Select(value => value.Entry).ToArray());
        }).ToArray();

        void Add(BatchUnprocessedEntry entry, bool isCompleted)
        {
            var key = string.IsNullOrWhiteSpace(entry.SourceReportPath)
                ? "未取得:" + entry.ReportFileName + "|" + entry.StudentName : Normalize(entry.SourceReportPath);
            if (!groups.TryGetValue(key, out var items)) groups.Add(key, items = []);
            items.Add((entry, isCompleted));
        }
    }

    public static IReadOnlyList<IReadOnlyList<BatchUnprocessedLine>> CreatePages(IReadOnlyList<BatchReportSummaryGroup> reports,
        Func<string, double>? measureHalfWidthUnits = null)
    {
        var pages = new List<IReadOnlyList<BatchUnprocessedLine>>();
        var current = new List<BatchUnprocessedLine>();
        var ambiguous = reports.GroupBy(report => report.ReportFileName, StringComparer.OrdinalIgnoreCase)
            .Where(group => group.Count() > 1).Select(group => group.Key).ToHashSet(StringComparer.OrdinalIgnoreCase);
        for (var index = 0; index < reports.Count; index++)
        {
            var report = reports[index];
            var heading = Wrap($"{index + 1}. {report.StudentName} / {report.ReportFileName}", true).ToList();
            heading.AddRange(Wrap($"作成済み：{report.Completed.Count}件　未作成・要確認：{report.Pending.Count}件"));
            if (ambiguous.Contains(report.ReportFileName)) heading.AddRange(Wrap("場所：" + report.SourceReportPath));
            var block = heading.ToList();
            var items = report.Completed.Select(entry => (Entry: entry, Completed: true))
                .Concat(report.Pending.Select(entry => (Entry: entry, Completed: false)))
                .OrderBy(value => value.Entry.TestNumber ?? int.MaxValue);
            foreach (var (entry, isCompleted) in items)
            {
                var number = entry.TestNumber is { } n ? $"テスト{n}" : "レポート";
                var marker = isCompleted ? "○" : "－";
                var detail = string.IsNullOrWhiteSpace(entry.Range) && string.IsNullOrWhiteSpace(entry.QuestionCount)
                    ? "" : $"　範囲：{Value(entry.Range)}　問題数：{Value(entry.QuestionCount)}";
                block.AddRange(Wrap($"{marker}【{entry.Status}】{number}：{entry.MaterialName}{detail}", !isCompleted));
                block.AddRange(Wrap(isCompleted ? "  出力：" + entry.Reason : "  理由：" + entry.Reason));
            }
            if (report.Completed.Count + report.Pending.Count == 0)
                block.AddRange(Wrap("依頼・作成結果の記録がありません。レポートの読み取りを確認してください。"));
            block.Add(new(""));
            if (current.Count > 0 && (block.Count > BatchUnprocessedLayout.LinesPerPage ||
                current.Count + block.Count > BatchUnprocessedLayout.LinesPerPage)) NextPage();
            foreach (var line in block)
            {
                if (current.Count == BatchUnprocessedLayout.LinesPerPage)
                {
                    NextPage();
                    if (heading.Count < 10) current.AddRange(heading);
                    current.Add(new($"（レポート{index + 1}の続き）", true));
                }
                current.Add(line);
            }
        }
        if (reports.Count == 0) current.Add(new("レポート・作成結果の記録がありません。", true));
        if (current.Count > 0) pages.Add(current.ToArray());
        return pages;

        IEnumerable<BatchUnprocessedLine> Wrap(string text, bool bold = false) =>
            BatchUnprocessedLayout.Wrap(text, measureHalfWidthUnits).Select(line => new BatchUnprocessedLine(line, bold));
        void NextPage() { if (current.Count > 0) pages.Add(current.ToArray()); current = []; }
    }

    private static string Normalize(string path) => path.Replace('\\', '/');
    private static string Value(string text) => string.IsNullOrWhiteSpace(text) || text == "-" ? "（未取得）" : text;
}
