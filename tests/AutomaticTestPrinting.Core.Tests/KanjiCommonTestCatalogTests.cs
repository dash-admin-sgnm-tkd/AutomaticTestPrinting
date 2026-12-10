using AutomaticTestPrinting.Core.Models;
using AutomaticTestPrinting.Core.Services;

namespace AutomaticTestPrinting.Core.Tests;

public sealed class KanjiCommonTestCatalogTests
{
    [Theory]
    [InlineData("漢字マスター1800共通テスト対策")]
    [InlineData("入試漢字マスター1800（四訂版） / 共通テスト対策")]
    [InlineData("【共通テスト対策】入試漢字マスター1800+4訂版")]
    public void CommonTestUsesItsOwnFourLineQuestionAndAnswerColumns(string name)
    {
        var profiles=ExcelTemplateProfileStore.LoadFromFile(Path.Combine(AppContext.BaseDirectory,"materials.json")).Profiles;
        var profile=Assert.Single(ExcelMaterialNameMatcher.FindBestMatches(profiles,name));
        Assert.Equal("kanji-master-1800-fourth-common-test",profile.Id);
        Assert.Equal("単語リスト",profile.QuestionListSheetName);
        Assert.Equal("A",profile.SourceNumberColumn);
        Assert.Equal("B",profile.SourceQuestionColumn);
        Assert.Equal("C",profile.SourceAnswerColumn);
        Assert.Equal(96,profile.MaximumQuestionNumber);
        Assert.True(profile.UseStandardQuestionTable);
        Assert.True(VerticalJapaneseQuestionLayout.UsesLayout(profile));
        Assert.Equal(10,profile.VerticalJapaneseQuestionsPerPage);
        const string question="共通する漢字を答える。\n1.選択肢一\n2.選択肢二\n3.選択肢三";
        const string answer="答\n1.一\n2.二\n3.三";
        var values=new object[,]{{"番号","問題","解答"},{1,question,answer}};
        var read=Assert.Single(ConfiguredQuestionTableReader.Read(values,profile,1,1));
        Assert.Equal(question,read.Question);
        Assert.Equal(answer,read.Answer);
    }

    [Fact]
    public void TenQuestionPagesKeepRightToLeftOrderAndAnswersOffStudentPage()
    {
        var questions=Enumerable.Range(1,11).Select(n=>new StackedQuestion(n,"設問\n1.一\n2.二\n3.三","正解\n1.一\n2.二\n3.三")).ToArray();
        var pages=VerticalJapaneseQuestionLayout.CreatePages(questions,false,330,155,10);
        Assert.Equal(2,pages.Count);
        Assert.Equal(10,pages[0].GetLength(1));
        Assert.Equal(1,pages[0][0,9]);
        Assert.Equal(10,pages[0][0,0]);
        Assert.Equal(11,pages[1][0,9]);
        Assert.All(pages,p=>{
            for(var c=0;c<p.GetLength(1);c++)Assert.Equal("",p[2,c]);
        });
        Assert.Throws<ArgumentOutOfRangeException>(()=>VerticalJapaneseQuestionLayout.CreatePages(questions,false,maximumColumns:0));
    }
}
