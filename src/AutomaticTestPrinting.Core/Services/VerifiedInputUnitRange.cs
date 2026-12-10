using AutomaticTestPrinting.Core.Models;

namespace AutomaticTestPrinting.Core.Services;

public static class VerifiedInputUnitRange
{
    public static (int Start, int End, int SourceMinimum, int SourceMaximum, string Label)? Resolve(
        ExcelTemplateProfile profile, int start, int end)
    {
        var mapping = profile.VerifiedInputUnitRanges;
        if (mapping.Count == 0) return null;
        if (start < profile.MinimumQuestionNumber || end < start || end > profile.MaximumQuestionNumber)
            throw new InvalidOperationException($"範囲は単元番号{profile.MinimumQuestionNumber}-{profile.MaximumQuestionNumber}で指定してください。単語・熟語の通し番号ではありません。");
        var first = 0; var last = 0;
        for (var unit = start; unit <= end; unit++)
        {
            if (!mapping.TryGetValue(unit, out var span) || span.Length != 2 || span[0] < 1 || span[1] < span[0] ||
                (unit > start && span[0] != last + 1))
                throw new InvalidOperationException($"単元{unit}の単語・熟語番号対応を確認できません。登録済みの対応表を確認してください。");
            if (unit == start) first = span[0];
            last = span[1];
        }
        return (first, last, mapping.Values.Min(v => v[0]), mapping.Values.Max(v => v[1]), $"単元{start}-{end}");
    }
}
