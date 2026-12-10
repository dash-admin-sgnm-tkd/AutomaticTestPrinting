using AutomaticTestPrinting.Core.Models;
using AutomaticTestPrinting.Core.Services;

namespace AutomaticTestPrinting.Core.Tests;

public sealed class BatchUnprocessedLayoutTests
{
    [Fact]
    public void UsesActualGlyphWidthsWhenRendererSuppliesThem()
    {
        var pages=BatchUnprocessedLayout.CreatePages([new("作成失敗","生徒","report.pdf",1,"教材","1-10","2",new string('W',500))],
            element=>element=="W"?10:2);
        var lines=pages.SelectMany(p=>p).Select(l=>l.Text).ToArray();
        Assert.Equal(500,lines.Sum(line=>line.Count(c=>c=='W')));
        Assert.All(lines,line=>Assert.True(line.Count(c=>c=='W')<=10));
    }

    [Fact]
    public void EmptyListClearlyStatesThatNothingWasSkipped()
    {
        var page=Assert.Single(BatchUnprocessedLayout.CreatePages([]));
        Assert.Contains("スキップ・未処理はありません",Assert.Single(page).Text);
    }

    [Fact]
    public void HundredsOfEntriesKeepAllReportsAndReasonsWithoutOverflow()
    {
        var entries=Enumerable.Range(1,150).Select(n=>new BatchUnprocessedEntry("スキップ",$"生徒{n}",$"report-{n}.pdf",n,
            $"教材{n}","1-100","25",$"理由番号{n}です。")).ToArray();
        var pages=BatchUnprocessedLayout.CreatePages(entries);
        Assert.True(pages.Count>1);
        Assert.All(pages,page=>Assert.InRange(page.Count,1,BatchUnprocessedLayout.LinesPerPage));
        var text=string.Join('\n',pages.SelectMany(p=>p).Select(l=>l.Text));
        for(var n=1;n<=150;n++)
        {
            Assert.Contains($"report-{n}.pdf",text);
            Assert.Contains($"理由番号{n}です。",text);
        }
    }

    [Fact]
    public void OversizedReasonContinuesAcrossPagesWithoutDroppingCharactersOrSplittingEmoji()
    {
        var reason=new string('難',5000)+string.Concat(Enumerable.Repeat("😀",200));
        var pages=BatchUnprocessedLayout.CreatePages([new("作成失敗","生徒","report.pdf",1,"教材","1-100","25",reason)]);
        var lines=pages.SelectMany(p=>p).Select(l=>l.Text).ToArray();
        Assert.True(pages.Count>1);
        Assert.All(pages,page=>Assert.InRange(page.Count,1,BatchUnprocessedLayout.LinesPerPage));
        Assert.Equal(5000,lines.Sum(line=>line.Count(c=>c=='難')));
        Assert.Equal(200,string.Concat(lines).Split("😀",StringSplitOptions.None).Length-1);
        Assert.All(lines,line=>Assert.False(line.Length>0 && (char.IsHighSurrogate(line[^1])||char.IsLowSurrogate(line[0]))));
        Assert.Contains(lines,line=>line.Contains("続き",StringComparison.Ordinal));
    }

    [Fact]
    public void SameNamedReportsRemainSeparateAndEveryEntryShowsItsStatus()
    {
        var pages=BatchUnprocessedLayout.CreatePages([
            new("対象外科目","生徒","report.pdf",1,"数学","1-10","2","数学は自動作成対象外","A/report.pdf"),
            new("作成失敗","生徒","report.pdf",1,"英語","1-100","25","ファイルがありません","B/report.pdf")]);
        var text=string.Join('\n',pages.SelectMany(p=>p).Select(l=>l.Text));
        Assert.Contains("【対象外科目】",text);
        Assert.Contains("【作成失敗】",text);
        Assert.Contains("数学は自動作成対象外",text);
        Assert.Contains("ファイルがありません",text);
        Assert.Contains("A/report.pdf",text);
        Assert.Contains("B/report.pdf",text);
    }
}
