namespace AutomaticTestPrinting.Core.Services;

public sealed record AdaptiveGrammarPage(int StartIndex, int Count, double Height);

public static class AdaptiveGrammarPagination
{
    public static IReadOnlyList<AdaptiveGrammarPage> Plan(IReadOnlyList<double> heights, int maximumQuestions = 25, double pageHeight = 1500)
    {
        if (maximumQuestions < 1 || !double.IsFinite(pageHeight) || pageHeight <= 0)
            throw new ArgumentOutOfRangeException(nameof(maximumQuestions));
        var pages = new List<AdaptiveGrammarPage>();
        var start = 0;
        var count = 0;
        var height = 0d;
        for (var index = 0; index < heights.Count; index++)
        {
            var next = heights[index];
            if (!double.IsFinite(next) || next <= 0 || next > pageHeight)
                throw new ArgumentOutOfRangeException(nameof(heights));
            if (count > 0 && (count == maximumQuestions || height + next > pageHeight))
            {
                pages.Add(new(start, count, height));
                start = index;
                count = 0;
                height = 0;
            }
            height += next;
            count++;
        }
        if (count > 0) pages.Add(new(start, count, height));
        return pages;
    }
}
