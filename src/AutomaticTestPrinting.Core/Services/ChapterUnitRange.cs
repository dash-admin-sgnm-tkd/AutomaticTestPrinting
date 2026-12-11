using System.Text;
using System.Text.RegularExpressions;
using AutomaticTestPrinting.Core.Models;

namespace AutomaticTestPrinting.Core.Services;

public static partial class ChapterUnitRange
{
    public static (int Start, int End, string Label)? Resolve(ExcelTemplateProfile profile, string notes, int startUnit, int endUnit)
    {
        var match = ChapterRegex().Match(notes.Normalize(NormalizationForm.FormKC).Trim());
        if (profile.ChapterUnitQuestionRanges.Count == 0) return null;
        var notesKey=string.Concat(notes.Normalize(NormalizationForm.FormKC).Where(c=>!char.IsWhiteSpace(c)));
        var rearrangement=PolarisSubquestionExpander.ExpansionId(profile)=="final-polaris-1" && notesKey=="整序ユニットごと";
        if (!match.Success && !rearrangement) return null;
        var chapter = rearrangement?2:int.Parse(match.Groups[1].Value, System.Globalization.CultureInfo.InvariantCulture);
        if (startUnit < 1 || endUnit < startUnit || (long)endUnit - startUnit > profile.ChapterUnitQuestionRanges.Count)
            throw new InvalidOperationException("Chapter内の単元番号の範囲を確認してください。");
        var first = 0;
        var last = 0;
        for (var unit = startUnit; unit <= endUnit; unit++)
        {
            if (!profile.ChapterUnitQuestionRanges.TryGetValue($"{chapter}:{unit}", out var span) || span.Length != 2 ||
                span[0] < 1 || span[1] < span[0] || span[1] > profile.MaximumQuestionNumber ||
                (unit > startUnit && span[0] != last + 1))
                throw new InvalidOperationException($"Chapter {chapter}・単元{unit}の対応を確認できません。章・単元番号を原本と照合してください。");
            if (unit == startUnit) first = span[0];
            last = span[1];
        }
        return (first, last, $"Chapter {chapter}・単元{startUnit}-{endUnit}");
    }

    [GeneratedRegex(@"^Chapter\s*(\d{1,2})$", RegexOptions.IgnoreCase)]
    private static partial Regex ChapterRegex();
}
