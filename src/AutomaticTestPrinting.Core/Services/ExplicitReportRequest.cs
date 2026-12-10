using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace AutomaticTestPrinting.Core.Services;

public static partial class ExplicitReportRequest
{
    public static bool TryReadSingleSelection(string text, out string range, out int count)
    {
        range = "";
        count = 0;
        var value = string.Concat(text.Normalize(NormalizationForm.FormKC).Where(c => !char.IsWhiteSpace(c)));
        var match = SelectionRegex().Match(value);
        if (!match.Success || !int.TryParse(match.Groups[1].Value, CultureInfo.InvariantCulture, out var start) ||
            !int.TryParse(match.Groups[2].Value, CultureInfo.InvariantCulture, out var end) || start < 1 || end < start ||
            !int.TryParse(match.Groups[3].Value, CultureInfo.InvariantCulture, out count) || count is < 1 or > 200)
        {
            count = 0;
            return false;
        }
        range = $"{start}-{end}";
        return true;
    }

    [GeneratedRegex(@"^(\d+)[-ー〜～~–—](\d+)(?:の中)?から(\d+)(?:問|題)?(?:出題)?$")]
    private static partial Regex SelectionRegex();
}
