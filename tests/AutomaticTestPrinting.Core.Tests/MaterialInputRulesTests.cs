using AutomaticTestPrinting.Core.Services;

namespace AutomaticTestPrinting.Core.Tests;

public sealed class MaterialInputRulesTests
{
    [Fact]
    public void LecturerEditsRemainAvailableWithProvenance()
    {
        Assert.Equal(386, MaterialInputRules.All.Count);
        var entry = Assert.Single(MaterialInputRules.Find("古文レベル別問題集2 初級編"));
        Assert.Contains("1-26", entry.Instructions);
        Assert.Equal("古文", entry.Subject);
        Assert.Equal(15, entry.SourceRow);
        Assert.Contains("E15", entry.SourceLocation);
        Assert.NotEmpty(MaterialInputRules.Find("阪大の国語15カ年[第3版]"));
    }

    [Fact]
    public void SearchAcceptsSubjectAndBookNameAndIgnoresWidthAndSpaces()
    {
        var results = MaterialInputRules.Search("古文 レベル別");
        Assert.NotEmpty(results);
        Assert.All(results, r => Assert.Equal("古文", r.Subject));
        Assert.Empty(MaterialInputRules.Search("存在しない教材abcdef"));
        Assert.NotEmpty(MaterialInputRules.Find("英単語ターゲット１９００"));
        Assert.Empty(MaterialInputRules.Find(""));
        Assert.Empty(MaterialInputRules.Find("ポラリス"));
    }

    [Fact]
    public void GuidanceDoesNotEnableUnmappedPdfOrExcludeStageTests()
    {
        var before = SharedMaterialCatalog.CreatePdfProfiles().Select(p => p.Id).ToArray();
        Assert.NotEmpty(MaterialInputRules.Find("古文レベル別問題集6 最上級編"));
        Assert.Equal(before, SharedMaterialCatalog.CreatePdfProfiles().Select(p => p.Id));
        Assert.Contains(MaterialInputRules.All, r => r.Subject == "化学" && r.Instructions.Contains("対象外", StringComparison.Ordinal));
    }
}
