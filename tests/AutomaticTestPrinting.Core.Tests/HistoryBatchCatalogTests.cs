using AutomaticTestPrinting.Core.Services;

namespace AutomaticTestPrinting.Core.Tests;

public sealed class HistoryBatchCatalogTests
{
    [Fact]
    public void WorldHistoryFourthEditionUsesItsUniqueInternalSerial()
    {
        var p=Assert.Single(ExcelTemplateProfileStore.LoadDefault().Profiles,p=>p.Id=="verified-worldhistory-20261210-fourth");
        Assert.Equal("F",p.SourceNumberColumn);
        Assert.Equal("B",p.SourceDisplayNumberColumn);
        Assert.Equal("D",p.SourceQuestionColumn);
        Assert.Equal("E",p.SourceAnswerColumn);
        Assert.Equal(4251,p.MaximumQuestionNumber);
        Assert.Contains("Excel通し番号指定",p.DisplayName);
        Assert.Equal(15,p.OriginalGrammarQuestionsPerPage);
    }
    [Fact]
    public void OudoUsesTheMeaningColumnRatherThanTheDummyWordColumn()
    {
        var p=Assert.Single(ExcelTemplateProfileStore.LoadDefault().Profiles,p=>p.Id=="verified-vocab-20261210-oudo");
        Assert.Equal("データ",p.QuestionListSheetName);
        Assert.Equal("A",p.SourceNumberColumn);
        Assert.Equal("B",p.SourceQuestionColumn);
        Assert.Equal("H",p.SourceAnswerColumn);
        Assert.Equal("C",p.SourceDisplayNumberColumn);
        Assert.Equal(2000,p.MaximumQuestionNumber);
        Assert.Equal(50,p.OriginalGrammarQuestionsPerPage);
    }
    [Fact]
    public void HistoryProfilesKeepThemeNumberingAndValidQuestionCounts()
    {
        var profiles=ExcelTemplateProfileStore.LoadDefault().Profiles.Where(p=>p.Id.StartsWith("verified-history-20261210-",StringComparison.Ordinal)).ToArray();
        Assert.Equal(5,profiles.Length);
        Assert.All(profiles,p=>{
            Assert.Equal("D",p.SourceQuestionColumn);
            Assert.Equal("E",p.SourceAnswerColumn);
            Assert.Equal(64,p.VerifiedWorkbookSha256.Length);
            Assert.True(p.UseStandardQuestionTable);
        });
        var thematic=profiles.Where(p=>p.SourceRangeUsesPrefix).ToArray();
        Assert.Equal(4,thematic.Length);
        Assert.All(thematic,p=>{
            Assert.Equal("C",p.SourceRangeColumn);
            Assert.Equal("C",p.SourceDisplayNumberColumn);
            Assert.Equal(15,p.OriginalGrammarQuestionsPerPage);
            Assert.Equal("講師用解答",p.TeacherSheetName);
            Assert.All(p.RangeQuestionCounts.Values,n=>Assert.True(n>0));
        });
        var updated=Assert.Single(profiles,p=>p.WorkbookFileName.Contains("20240805",StringComparison.Ordinal));
        Assert.Equal(81,updated.MaximumQuestionNumber);
        Assert.Equal(400,updated.RangeQuestionCounts.Values.Sum());
        var old=Assert.Single(profiles,p=>!p.SourceRangeUsesPrefix);
        Assert.Equal(4409,old.MaximumQuestionNumber);
        Assert.Equal(10,old.OriginalGrammarQuestionsPerPage);
    }
}
