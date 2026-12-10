using AutomaticTestPrinting.Core.Models;
using AutomaticTestPrinting.Core.Services;

namespace AutomaticTestPrinting.Core.Tests;

public sealed class ReportMultipleColumnTests
{
    [Fact]
    public void WholeRangeNoteFillsOnlyAnEmptyRangeCell()
    {
        var page=Page(2,true);
        page=page with{Words=[..page.RecognizedWords.Select(w=>w.Text=="1-100"?w with{Text="--"}:w),new("全範囲",500,147,60,20,4)]};
        var rows=ReportTableExtractor.ExtractNormalTestRequests([page]);
        Assert.Equal("全範囲",rows[0].Range);Assert.Equal("101-200",rows[1].Range);
    }
    [Fact]
    public void ReadsBothHomeworkTablesOnTheSamePageInOrder()
    {
        var first = Page(2, true);
        var second = first with { Words = first.RecognizedWords.Select(w => w with { Top = w.Top + 400, LineIndex = w.LineIndex + 20 }).ToArray(),
            TableLines = first.TableLines!.Select(l => new RecognizedTableLine(l.X1,l.Y1+400,l.X2,l.Y2+400)).ToArray() };
        var page = first with { PixelHeight = 950, Words = [..first.RecognizedWords,..second.RecognizedWords], TableLines = [..first.TableLines!,..second.TableLines!] };
        var requests = ReportTableExtractor.ExtractNormalTestRequests([page]);
        Assert.Equal(["1-100","101-200","1-100","101-200"], requests.Select(r => r.Range));
    }

    [Fact]
    public void ReadsHomeworkTablesAcrossPagesWithoutReadingPastHomework()
    {
        var first = Page(2, true);
        var second = first with { PageNumber = 2 };
        var requests = ReportTableExtractor.ExtractNormalTestRequests([first, second]);
        Assert.Equal([1,1,2,2], requests.Select(r => r.PageNumber));
    }

    [Fact]
    public void NativeEmptyRequestCellsDoNotRaiseMissingRequestWarning()
    {
        var page = Page(2, true);
        page = page with { Words = page.RecognizedWords.Where(w => w.Top != 310 || w.Left < 300).ToArray() };
        Assert.Empty(ReportTableExtractor.ExtractNormalTestRequests([page]));
        Assert.False(ReportTableExtractor.HasUnparsedRequestCells([page]));
        var letters=page.RecognizedWords.SelectMany(w=>w.Text.Select((c,i)=>new RecognizedWord(c.ToString(),w.Left+i*w.Width/w.Text.Length,w.Top,w.Width/w.Text.Length,w.Height,w.LineIndex))).ToArray();
        Assert.True(PdfReportTextExtractionService.IsUsable(page with{Words=letters,Text=page.Text+new string('あ',50)}));
    }
    [Theory]
    [InlineData(2)]
    [InlineData(3)]
    public void MergedMaterialHeaderKeepsEachRequestedRangeSeparate(int count)
    {
        var page = Page(count, mergedMaterial: true);
        var requests = ReportTableExtractor.ExtractNormalTestRequests([page]);
        Assert.Equal(count, requests.Count);
        for (var i = 0; i < count; i++)
        {
            Assert.Equal("英単語ターゲット1900", requests[i].MaterialName);
            Assert.Equal($"{i * 100 + 1}-{(i + 1) * 100}", requests[i].Range);
            Assert.Equal(25 + i, requests[i].QuestionCount);
            Assert.Equal(i == 1 ? "派生語" : "", requests[i].MaterialNotes);
        }
    }

    [Fact]
    public void SeparateWideHeadersDoNotLeakIntoAdjacentColumns()
    {
        var requests = ReportTableExtractor.ExtractNormalTestRequests([Page(2, mergedMaterial: false)]);
        Assert.Equal(2, requests.Count);
        Assert.Equal("左の教材名が長くて二行になる教材", requests[0].MaterialName);
        Assert.Equal("右の教材", requests[1].MaterialName);
        Assert.DoesNotContain("右", requests[0].MaterialName);
    }

    [Fact]
    public void PageBordersAreNotReadAsExtraRequestColumns()
    {
        var page = Page(2, mergedMaterial: true);
        page = page with { TableLines = [..page.TableLines!,
            new(0,0,1250,0), new(0,480,1250,480), new(0,0,0,480), new(1250,0,1250,480),
            new(20,300,300,300), new(20,340,300,340), new(20,300,20,340)] };
        var requests = ReportTableExtractor.ExtractNormalTestRequests([page]);
        Assert.Equal(2, requests.Count);
        Assert.All(requests, r => Assert.Equal("英単語ターゲット1900", r.MaterialName));
    }

    [Fact]
    public void BlankRequestInAnotherRangeColumnDoesNotCreateTest()
    {
        var page = Page(3, mergedMaterial: true);
        page = page with { Words = page.RecognizedWords.Where(w => w.Text != "26").ToArray() };
        var requests = ReportTableExtractor.ExtractNormalTestRequests([page]);
        Assert.Equal(2, requests.Count);
        Assert.Equal(["1-100", "201-300"], requests.Select(r => r.Range));
    }

    private static RecognizedReportPage Page(int count, bool mergedMaterial)
    {
        var width = 1200d;
        var left = 300d;
        var columnWidth = (width - left) / count;
        var words = new List<RecognizedWord>
        {
            new("次回までの宿題", 10, 10, 180, 20, 0),
            new("高校英語", 500, 50, 100, 20, 1),
            new("月日", 10, 180, 60, 20, 5),
            new("テスト作成依頼", 10, 310, 180, 20, 9)
        };
        var rules = new List<RecognizedTableLine>();
        foreach (var y in new double[] { 40, 80, 140, 175, 205, 300, 340 })
            rules.Add(new(left, y, width, y));
        rules.Add(new(left, 40, left, 340));
        rules.Add(new(width, 40, width, 340));
        for (var i = 0; i < count; i++)
        {
            var x = left + i * columnWidth;
            if (i > 0)
            {
                // Subject is merged; material may be merged, notes/ranges are not.
                rules.Add(new(x, mergedMaterial ? 140 : 80, x, 340));
            }
            if (!mergedMaterial)
            {
                if (i == 0)
                {
                    words.Add(new("左の教材名が長くて", x + 5, 85, columnWidth - 10, 20, 2));
                    words.Add(new("二行になる教材", x + 5, 112, columnWidth - 10, 20, 3));
                }
                else words.Add(new("右の教材", x + 25, 100, 100, 20, 2));
            }
            if (i == 1) words.Add(new("派生語", x + columnWidth / 2 - 30, 147, 60, 20, 4));
            words.Add(new($"{i * 100 + 1}-{(i + 1) * 100}", x + columnWidth / 2 - 45, 180, 90, 20, 5));
            words.Add(new($"{25 + i}", x + columnWidth / 2 - 15, 310, 30, 20, 9));
        }
        if (mergedMaterial) words.Add(new("英単語ターゲット1900", 610, 100, 280, 20, 2));
        return new(1, 0, "次回までの宿題 テスト作成依頼", (int)width, 500, words, TableLines: rules);
    }
}
