using AutomaticTestPrinting.Core.Models;
using AutomaticTestPrinting.Core.Services;

namespace AutomaticTestPrinting.Core.Tests;

public sealed class ChapterUnitRangeTests
{
    private static ExcelTemplateProfile Profile => new() { MaximumQuestionNumber = 200,
        ChapterUnitQuestionRanges = new Dictionary<string,int[]> { ["3:1"] = [101,110], ["3:2"] = [111,125], ["3:4"] = [150,160] } };

    [Fact]
    public void ResolvesExplicitChapterAndUnitRangeToSerials()
    {
        var result = ChapterUnitRange.Resolve(Profile, "Ｃｈａｐｔｅｒ３", 1, 2);
        Assert.Equal((101,125,"Chapter 3・単元1-2"), result);
    }

    [Theory]
    [InlineData("",1,2)]
    [InlineData("Chapter3の一部",1,2)]
    public void DoesNotInferAnUnspecifiedChapter(string notes,int start,int end) =>
        Assert.Null(ChapterUnitRange.Resolve(Profile,notes,start,end));

    [Fact]
    public void RejectsMissingUnitsInsteadOfIncludingUnrelatedQuestions() =>
        Assert.Throws<InvalidOperationException>(()=>ChapterUnitRange.Resolve(Profile,"Chapter3",1,4));
}
