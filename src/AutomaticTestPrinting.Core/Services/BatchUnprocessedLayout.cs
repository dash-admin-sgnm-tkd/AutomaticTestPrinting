using System.Globalization;
using AutomaticTestPrinting.Core.Models;

namespace AutomaticTestPrinting.Core.Services;

public static class BatchUnprocessedLayout
{
    public const int LinesPerPage = 40;
    public const int HalfWidthUnitsPerLine = 100;

    public static IReadOnlyList<IReadOnlyList<BatchUnprocessedLine>> CreatePages(IReadOnlyList<BatchUnprocessedEntry> entries,
        Func<string, double>? measureHalfWidthUnits = null, bool completedList = false)
    {
        ArgumentNullException.ThrowIfNull(entries);
        var pages = new List<IReadOnlyList<BatchUnprocessedLine>>();
        var ambiguousReports = entries.GroupBy(entry => entry.ReportFileName, StringComparer.OrdinalIgnoreCase)
            .Where(group => group.Select(entry => entry.SourceReportPath).Where(path => !string.IsNullOrWhiteSpace(path))
                .Distinct(StringComparer.OrdinalIgnoreCase).Skip(1).Any())
            .Select(group => group.Key).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var current = new List<BatchUnprocessedLine>();
        if (entries.Count == 0)
            current.Add(new(completedList ? "作成できたテストはありません。" : "スキップ・未処理はありません。", true));
        for (var index = 0; index < entries.Count; index++)
        {
            var entry = entries[index];
            var number = entry.TestNumber is { } n ? $" / テスト{n}" : " / レポート単位";
            var block = new List<BatchUnprocessedLine>();
            if (completedList)
            {
                Add($"{index + 1}. {Value(entry.StudentName)}{number} / {Value(entry.ReportFileName)}", true);
                Add($"教材：{Value(entry.MaterialName)}　範囲：{Value(entry.Range)}　問題数：{Value(entry.QuestionCount)}　出力：{Value(entry.Reason)}");
            }
            else
            {
                Add($"{index + 1}. 【{entry.Status}】{Value(entry.StudentName)}{number}", true);
                Add($"教材：{Value(entry.MaterialName)}");
                Add($"範囲：{Value(entry.Range)}　問題数：{Value(entry.QuestionCount)}");
                Add($"レポート：{Value(entry.ReportFileName)}");
                Add($"理由：{Value(entry.Reason)}");
            }
            if (ambiguousReports.Contains(entry.ReportFileName)) Add($"場所：{Value(entry.SourceReportPath)}");
            block.Add(new(""));

            if (block.Count <= LinesPerPage && current.Count + block.Count > LinesPerPage) NextPage();
            foreach (var line in block)
            {
                if (current.Count == LinesPerPage)
                {
                    NextPage();
                    current.Add(new("（前の項目の続き）", true));
                }
                current.Add(line);
            }

            void Add(string text, bool emphasis = false)
            {
                block.AddRange(Wrap(text, measureHalfWidthUnits).Select(part => new BatchUnprocessedLine(part, emphasis)));
            }
        }
        if (current.Count > 0) pages.Add(current.ToArray());
        return pages;

        void NextPage()
        {
            if (current.Count > 0) pages.Add(current.ToArray());
            current = [];
        }
    }

    private static string Value(string value) => string.IsNullOrWhiteSpace(value) ? "（未取得）" : value;

    internal static IEnumerable<string> Wrap(string text, Func<string, double>? measureHalfWidthUnits)
    {
        foreach (var paragraph in text.ReplaceLineEndings("\n").Split('\n'))
        {
            var line = new System.Text.StringBuilder();
            double width = 0;
            var elements = StringInfo.GetTextElementEnumerator(paragraph.Replace("\t", "  ", StringComparison.Ordinal));
            while (elements.MoveNext())
            {
                var element = elements.GetTextElement();
                var units = measureHalfWidthUnits?.Invoke(element) ??
                    (element.Any(char.IsSurrogate) ? element.Length * 2 : element.Any(character => character > 127) ? 2 : 1);
                if (width + units > HalfWidthUnitsPerLine)
                {
                    yield return line.ToString();
                    line.Clear();
                    width = 0;
                }
                line.Append(element);
                width += units;
            }
            yield return line.ToString();
        }
    }
}
