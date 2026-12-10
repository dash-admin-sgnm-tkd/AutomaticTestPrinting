using AutomaticTestPrinting.Core.Services;

namespace AutomaticTestPrinting.Core.Tests;

public sealed class JuniorSystemCatalogTests
{
    [Theory]
    [InlineData("junior-system-revised-20210616", "単語リスト", "A", "B", "C")]
    [InlineData("junior-system-revised-20210804", "問題解答リスト", "B", "C", "D")]
    [InlineData("junior-system-revised-20210804-english-answer", "問題解答リスト", "B", "D", "C")]
    public void EachEditionAndDirectionHasItsOwnExactProfile(string id, string sheet, string number, string question, string answer)
    {
        var profiles = ExcelTemplateProfileStore.LoadDefault().Profiles;
        var p = Assert.Single(profiles, p => p.Id == id);
        Assert.Equal(sheet, p.QuestionListSheetName);
        Assert.Equal(number, p.SourceNumberColumn);
        Assert.Equal(question, p.SourceQuestionColumn);
        Assert.Equal(answer, p.SourceAnswerColumn);
        Assert.True(p.UseConfiguredQuestionTable);
        Assert.Equal(1824, p.MaximumQuestionNumber);
        Assert.Equal(100, p.MaximumQuestionCount);
        Assert.Equal(50, p.OriginalGrammarQuestionsPerPage);
        Assert.Equal(64, p.VerifiedWorkbookSha256.Length);
        Assert.Equal(id, Assert.Single(ExcelMaterialNameMatcher.FindBestMatches(profiles, p.DisplayName)).Id);
    }

    [Fact]
    public void ExistingGenericAliasDoesNotSwitchToAnOlderFileOrReverseDirection()
    {
        var match = Assert.Single(ExcelMaterialNameMatcher.FindBestMatches(
            ExcelTemplateProfileStore.LoadDefault().Profiles, "中学版システム英単語（改訂版）"));
        Assert.Equal("batch-5d9302fd8b64d136", match.Id);
    }
}
