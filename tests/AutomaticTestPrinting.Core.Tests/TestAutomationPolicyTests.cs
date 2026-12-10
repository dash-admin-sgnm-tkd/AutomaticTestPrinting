using AutomaticTestPrinting.Core.Models;
using AutomaticTestPrinting.Core.Services;

namespace AutomaticTestPrinting.Core.Tests;

public sealed class TestAutomationPolicyTests
{
    [Fact]
    public void NativeRequestCellKeepsCompoundInstructionsForReviewInsteadOfTakingOneCount()
    {
        RecognizedWord[] words=[new("次回までの宿題",10,10,140,20,0),
            new("高校英語",380,50,80,20,1),new("高校英語",580,50,80,20,1),
            new("教材A",380,90,80,20,2),new("教材B",580,90,80,20,2),
            new("備考",380,125,80,20,3),new("月日",10,160,40,20,4),
            new("1-200",380,160,80,20,4),new("1-100",580,160,80,20,4),
            new("テスト作成依頼",10,310,140,20,5),new("２５",400,310,40,20,5),
            new("通常25",565,303,70,12,6),new("派生語25",565,322,70,12,7)];
        var rules=new List<RecognizedTableLine>();
        foreach(var y in new double[]{40,80,120,150,185,300,340})
        {
            rules.Add(new(300,y,700,y));rules.Add(new(300,y+1.9,700,y+1.9));rules.Add(new(300,y+3.8,700,y+3.8));
        }
        foreach(var x in new double[]{300,500,700})rules.Add(new(x,40,x,340));
        var requests=ReportTableExtractor.ExtractNormalTestRequests([new(1,0,"",1000,500,words,TableLines:rules)]);
        Assert.Equal(2,requests.Count);
        Assert.Equal("教材A",requests[0].MaterialName);
        Assert.Equal(25,requests[0].QuestionCount);
        Assert.Equal("高校英語",requests[0].Subject);
        Assert.Equal("備考",requests[0].MaterialNotes);
        Assert.Equal("教材B",requests[1].MaterialName);
        Assert.Equal(0,requests[1].QuestionCount);
        Assert.Equal("通常25 / 派生語25",requests[1].RequestDetails);
    }

    [Fact]
    public void RequestLabelDoesNotSwallowTheFirstColumnWhenInstructionsAreCloseToIt()
    {
        RecognizedWord[] words=[new("次回までの宿題",10,10,140,20,0),
            new("高校英語",210,50,80,20,1),new("教材A",210,90,80,20,2),
            new("月日",10,160,40,20,3),new("1-200",210,160,80,20,3),
            new("テスト作成依頼",10,310,140,20,4),new("普通50/派生50",170,310,150,20,4)];
        var rules=new List<RecognizedTableLine>();
        foreach(var y in new double[]{40,80,120,150,185,300,340})rules.Add(new(160,y,560,y));
        foreach(var x in new double[]{160,360,560})rules.Add(new(x,40,x,340));
        var request=Assert.Single(ReportTableExtractor.ExtractNormalTestRequests([new(1,0,"",1000,500,words,TableLines:rules)]));
        Assert.Equal("教材A",request.MaterialName);
        Assert.Equal(0,request.QuestionCount);
        Assert.Equal("普通50/派生50",request.RequestDetails);
    }

    [Theory]
    [InlineData("高校数学Ⅲ・C")]
    [InlineData("高校物理")]
    [InlineData("高校化学")]
    [InlineData("高校生物基礎")]
    public void ExcludesNormalTestUsingSubjectEvenWhenTitleHasNoSubject(string subject)
        => Assert.NotNull(TestAutomationPolicy.GetExclusionReason("セミナー", subject, []));

    [Theory]
    [InlineData("数学")]
    [InlineData("物理")]
    [InlineData("化学")]
    [InlineData("生物")]
    public void StageTestsRemainIncluded(string subject)
        => Assert.Null(TestAutomationPolicy.GetExclusionReason($"段階突破 {subject} 2021年度 日大 第1回", "高校"+subject, []));

    [Fact]
    public void UsesCatalogSubjectWithoutGuessingUnregisteredTitles()
    {
        SharedMaterialEntry[] entries=[new(){Id="math",Kind="Excel",DisplayName="青チャート",Subject="数学",Aliases=["チャート青"]}];
        Assert.NotNull(TestAutomationPolicy.GetExclusionReason("チャート青",catalog:entries));
        Assert.Null(TestAutomationPolicy.GetExclusionReason("未登録教材",catalog:entries));
        Assert.Null(TestAutomationPolicy.GetExclusionReason("生物についての英文読解", "高校英語", []));
    }

    [Fact]
    public void ExtractsSubjectAndMaterialWithoutWrappedHeadingOrNotes()
    {
        RecognizedWord[] words=[new("次回までの宿題",10,10,140,20,0),
            new("高校化学（",380,50,80,20,1),new("）",410,72,20,10,2),
            new("セミナー",380,92,80,20,3),new("備考の文章",380,125,80,20,4),
            new("月日",10,160,40,20,5),new("1-20",380,160,80,20,6),
            new("テスト作成依頼",10,300,140,20,7),new("2",400,302,40,20,8)];
        RecognizedTableLine[] rules=[new(300,40,500,40),new(300,85,500,85),new(300,120,500,120),new(300,150,500,150),new(300,185,500,185),new(300,40,300,320),new(500,40,500,320)];
        var request=Assert.Single(ReportTableExtractor.ExtractNormalTestRequests([new(1,0,"",1000,500,words,TableLines:rules)]));
        Assert.Equal("高校化学（）",request.Subject);
        Assert.Equal("セミナー",request.MaterialName);
        Assert.Equal("1-20",request.Range);
    }
}
