using AutomaticTestPrinting.Core.Models;
using AutomaticTestPrinting.Core.Services;

namespace AutomaticTestPrinting.Core.Tests;

public sealed class ReportRequestExpansionTests
{
    [Fact]
    public void IndependentCountsKeepTheirOwnRangesAndTotals()
    {
        var rows=ReportRequestExpansion.Expand(Request("集中講義","13-60","9-20から50問57 / -60から25問"));
        Assert.Equal(["9-20","57-60"],rows.Select(r=>r.Range));Assert.Equal([50,25],rows.Select(r=>r.QuestionCount));
    }
    [Fact]
    public void WholeExcelInstructionIsNotLimitedToMeaningQuestions()
    {
        var row=Assert.Single(ReportRequestExpansion.Expand(Request("【四訂版】ステップアップノート30","範囲を確認","全範囲からExcel / で15")));
        Assert.Equal("全範囲",row.Range);Assert.Equal(15,row.QuestionCount);Assert.DoesNotContain("助動詞",row.MaterialName);
    }
    [Fact]
    public void PhysicalPageRequestPreservesItsChapterAndUnitBounds()
    {
        var row=Assert.Single(ReportRequestExpansion.Expand(Request("大学入試はじめの英文読解ドリル","chapter1-1～chapter2-6","pdf2枚")));
        Assert.Equal("1_1-2_6",row.Range);Assert.Equal(2,row.QuestionCount);Assert.True(row.UsePdfPageCount);
    }
    [Fact]
    public void CountsWithoutTheWordQuestionsStillSplitExplicitRanges()
    {
        var rows=ReportRequestExpansion.Expand(Request("語彙1700","1601-1700,1-300","10ずつ"));
        Assert.Equal(["1601-1700","1-300"],rows.Select(r=>r.Range));Assert.All(rows,r=>Assert.Equal(10,r.QuestionCount));
    }
    [Fact]
    public void ExplicitNumberInstructionSelectsEverySpecifiedQuestion()
    {
        var row=Assert.Single(ReportRequestExpansion.Expand(Request("Vintage","21-40","問題番号21-40で / テスト作成お願い / します！")));
        Assert.Equal(20,row.QuestionCount);Assert.Equal("21-40",row.Range);
        Assert.Equal(0,Assert.Single(ReportRequestExpansion.Expand(Request("Vintage","21-40","問題番号21-40でテスト作成お願いします以外"))).QuestionCount);
    }
    [Fact]
    public void MixedRequestExplicitlyOverridesDerivedOnlyNoteWithoutLosingIt()
    {
        var source=Request("[六]英単語ターゲット1900","1-400","通常50派生語50") with{MaterialNotes="派生語"};
        var rows=ReportRequestExpansion.Expand(source);
        Assert.Equal(["","派生語"],rows.Select(r=>r.MaterialNotes));Assert.All(rows,r=>Assert.Equal(50,r.QuestionCount));
        Assert.Equal(source,Assert.Single(ReportRequestExpansion.Expand(source with{MaterialNotes="穴埋め"})) with{MaterialNotes="派生語"});
    }
    [Fact]
    public void WholeHomeworkPdfRangePreservesTheFinalSection()
    {
        var row=Assert.Single(ReportRequestExpansion.Expand(Request("できた!中2英語文法(中学基礎がため100%)","8~10-1","全範囲PDF印刷")));
        Assert.Equal("8_1-10_1",row.Range);Assert.True(row.PrintEntirePdfRange);Assert.Contains("セクション指定",row.MaterialName);
    }
    [Fact]
    public void StepUpMeaningInstructionUsesVerifiedSubset()
    {
        var row=Assert.Single(ReportRequestExpansion.Expand(Request("【四訂版】ステップアップノート30","範囲を確認","全範囲からExcel / で15、助動詞の意 / 味")));
        Assert.Equal(15,row.QuestionCount);Assert.Equal("全範囲",row.Range);Assert.Contains("助動詞の意味",row.MaterialName);
    }
    private static NormalTestRequestCandidate Request(string name,string range,string instruction) => new(name,range,0,2,true,RequestDetails:instruction);
    [Fact]
    public void SplitsExplicitPerRangeCountsWithoutFillingGaps()
    {
        var rows=ReportRequestExpansion.Expand(Request("英文法ポラリス1","221-232,233-245,311-323,350-375","10題ずつ"));
        Assert.Equal(["221-232","233-245","311-323","350-375"],rows.Select(r=>r.Range));
        Assert.All(rows,r=>Assert.Equal(10,r.QuestionCount));
    }
    [Fact]
    public void MovesDerivedWordInstructionToNotesAndPreservesOriginal()
    {
        var row=Assert.Single(ReportRequestExpansion.Expand(Request("[六]英単語ターゲット1900","1401-1900","派生語５０問")));
        Assert.Equal(50,row.QuestionCount);Assert.Equal("派生語",row.MaterialNotes);Assert.Equal("派生語５０問",row.RequestDetails);
    }
    [Fact]
    public void SplitsNormalAndDerivedWords()
    {
        var rows=ReportRequestExpansion.Expand(Request("[六]英単語ターゲット1900","601-800","派生語25、通常25"));
        Assert.Equal(["派生語",""],rows.Select(r=>r.MaterialNotes));Assert.All(rows,r=>Assert.Equal(25,r.QuestionCount));
    }
    [Fact]
    public void SplitsNormalAndGapFillRequestsWithoutLosingTheirSource()
    {
        var request=Request("【新版】速読英熟語 改訂版","1-74","通常25\n穴埋め25");
        var rows=ReportRequestExpansion.Expand(request);
        Assert.Equal(["","穴埋め"],rows.Select(r=>r.MaterialNotes));
        Assert.All(rows,r=>{Assert.Equal(25,r.QuestionCount);Assert.Equal("1-74",r.Range);Assert.Equal(request.RequestDetails,r.RequestDetails);});
        Assert.Equal(0,Assert.Single(ReportRequestExpansion.Expand(request with{MaterialName="ターゲット1900"})).QuestionCount);
    }
    [Fact]
    public void ShortAuxiliaryMeaningInstructionIsScopedToTheWholeSpecifiedBook()
    {
        var source=Request("【四訂版】ステップアップノート30","1-30","Excelで15、助動詞の意味");
        var row=Assert.Single(ReportRequestExpansion.Expand(source));
        Assert.Equal(15,row.QuestionCount);Assert.Equal("全範囲",row.Range);Assert.Contains("助動詞の意味",row.MaterialName);
        Assert.Equal(0,Assert.Single(ReportRequestExpansion.Expand(source with{Range="1-10"})).QuestionCount);
    }
    [Fact]
    public void SplitsKanjiWritingAndMeaningForTheExplicitEdition()
    {
        var rows=ReportRequestExpansion.Expand(Request("［四］漢字マスター1800(書きB)","321-480","書き50/意味15"));
        Assert.Equal([50,15],rows.Select(r=>r.QuestionCount));Assert.Contains("四訂版",rows[1].MaterialName);Assert.Contains("意味解答",rows[1].MaterialName);
    }
    [Theory]
    [InlineData("ターゲット1900","1-100","派生語50問以外")]
    [InlineData("別の教材","1-100","派生語50問")]
    [InlineData("ターゲット1900派生語","1-100","通常50")]
    [InlineData("ターゲット1900派生語","1-100","通常25派生語25")]
    [InlineData("英文法ポラリス1","221-232,233-","10題ずつ")]
    [InlineData("英文法ポラリス1","232-221,233-245","10題ずつ")]
    public void KeepsAmbiguousOrIncompleteInstructionsForReview(string name,string range,string instruction)
    {
        var request=Request(name,range,instruction);Assert.Equal(request,Assert.Single(ReportRequestExpansion.Expand(request)));
    }
}
