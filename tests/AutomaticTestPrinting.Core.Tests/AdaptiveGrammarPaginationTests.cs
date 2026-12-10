using AutomaticTestPrinting.Core.Services;

namespace AutomaticTestPrinting.Core.Tests;

public sealed class AdaptiveGrammarPaginationTests
{
    [Fact]
    public void ShortQuestionsKeep25PerPage()
    {
        var pages=AdaptiveGrammarPagination.Plan(Enumerable.Repeat(60d,51).ToArray());
        Assert.Equal([25,25,1],pages.Select(page=>page.Count));
        Assert.Equal([0,25,50],pages.Select(page=>page.StartIndex));
    }

    [Fact]
    public void LongQuestionsStartANewPageAndAreNeverSplitOrLost()
    {
        var heights=Enumerable.Repeat(60d,24).Concat([200d,300d,400d]).ToArray();
        var pages=AdaptiveGrammarPagination.Plan(heights);
        Assert.Equal([24,3],pages.Select(page=>page.Count));
        Assert.Equal(heights.Length,pages.Sum(page=>page.Count));
        Assert.All(pages,page=>{Assert.InRange(page.Count,1,25);Assert.InRange(page.Height,1,1500);});
        Assert.Equal(Enumerable.Range(0,heights.Length),pages.SelectMany(page=>Enumerable.Range(page.StartIndex,page.Count)));
    }

    [Theory]
    [InlineData(0)]
    [InlineData(1501)]
    [InlineData(double.NaN)]
    public void RejectsUnprintableHeights(double height) =>
        Assert.Throws<ArgumentOutOfRangeException>(()=>AdaptiveGrammarPagination.Plan([height]));
}
