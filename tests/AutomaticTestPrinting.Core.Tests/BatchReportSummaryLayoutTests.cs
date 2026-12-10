using AutomaticTestPrinting.Core.Models;
using AutomaticTestPrinting.Core.Services;

namespace AutomaticTestPrinting.Core.Tests;

public sealed class BatchReportSummaryLayoutTests
{
    [Fact]
    public void OneReportShowsBothCompletedAndUnprocessedMaterialsAndReasons()
    {
        var groups=BatchReportSummaryLayout.CreateGroups([
            new("A/report.pdf",new("p.pdf","a.pdf"),new("生徒A","教材1","1-100",25,1))],
            [new("スキップ","生徒A","report.pdf",2,"教材2","101-200","50","使用ファイルがありません","A/report.pdf"),
             new("作成失敗","生徒A","report.pdf",3,"教材3","1-50","10","PDFの保存に失敗しました","A/report.pdf")]);
        var report=Assert.Single(groups);
        Assert.Single(report.Completed);
        Assert.Equal(2,report.Pending.Count);
        var text=Text(BatchReportSummaryLayout.CreatePages(groups));
        Assert.Contains("作成済み：1件",text);
        Assert.Contains("未作成・要確認：2件",text);
        Assert.Contains("【作成済み】テスト1：教材1",text);
        Assert.Contains("【スキップ】テスト2：教材2",text);
        Assert.Contains("使用ファイルがありません",text);
        Assert.Contains("【作成失敗】テスト3：教材3",text);
        Assert.True(text.IndexOf("テスト1",StringComparison.Ordinal)<text.IndexOf("テスト2",StringComparison.Ordinal));
    }

    [Fact]
    public void SameStudentAndFilenameInDifferentFoldersStaySeparateAndFollowReportOrder()
    {
        var groups=BatchReportSummaryLayout.CreateGroups([
            new("A/report.pdf",new("a.pdf",null),new("生徒","教材A","1-10",1,1)),
            new("B/report.pdf",new("b.pdf",null),new("生徒","教材B","1-10",1,1))],
            [new("スキップ","生徒","report.pdf",2,"教材C","1-10","1","理由","A\\report.pdf")],
            ["B/report.pdf","A/report.pdf"]);
        Assert.Equal(2,groups.Count);
        Assert.Equal("B/report.pdf",groups[0].SourceReportPath);
        Assert.Single(groups[1].Pending);
        var text=Text(BatchReportSummaryLayout.CreatePages(groups));
        Assert.Contains("場所：A/report.pdf",text);
        Assert.Contains("場所：B/report.pdf",text);
    }

    [Fact]
    public void ReportsWithNoSuccessfulTestsAreStillShown()
    {
        var groups=BatchReportSummaryLayout.CreateGroups([],
            [new("読み取り失敗","（氏名未取得）","failed.pdf",null,"レポート全体","","","読み取れません","failed.pdf")]);
        var text=Text(BatchReportSummaryLayout.CreatePages(groups));
        Assert.Contains("作成済み：0件",text);
        Assert.Contains("未作成・要確認：1件",text);
        Assert.Contains("読み取れません",text);
    }

    [Fact]
    public void LongReasonPreservesContentAndReportHeadingOnContinuedPages()
    {
        var groups=BatchReportSummaryLayout.CreateGroups([],
            [new("作成失敗","生徒","report.pdf",1,"教材","1-100","25",new string('難',5000),"report.pdf")]);
        var pages=BatchReportSummaryLayout.CreatePages(groups);
        Assert.True(pages.Count>1);
        Assert.All(pages,page=>Assert.InRange(page.Count,1,40));
        Assert.Equal(5000,Text(pages).Count(c=>c=='難'));
        Assert.All(pages,page=>Assert.Contains(page,line=>line.Text.Contains("report.pdf",StringComparison.Ordinal)));
    }

    [Fact]
    public void UnreadReportOrderDoesNotDisappearWhenNoOtherResultExists()
    {
        var groups=BatchReportSummaryLayout.CreateGroups([],[],["not-read.pdf"]);
        Assert.Single(groups);
        Assert.Contains("読み取りを確認",Text(BatchReportSummaryLayout.CreatePages(groups)));
        Assert.Single(BatchReportSummaryLayout.CreatePages([]));
    }

    private static string Text(IReadOnlyList<IReadOnlyList<BatchUnprocessedLine>> pages)=>
        string.Join('\n',pages.SelectMany(page=>page).Select(line=>line.Text));
}
