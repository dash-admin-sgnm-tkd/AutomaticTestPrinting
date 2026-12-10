using AutomaticTestPrinting.Core.Models;
using AutomaticTestPrinting.Core.Services;

namespace AutomaticTestPrinting.Core.Tests;

public sealed class BatchCompletedListTests
{
    [Fact]
    public void SuccessListKeepsStudentMaterialRangeCountAndOutputKind()
    {
        GeneratedReportTest[] successes=[new("A/report.pdf",new("problem.pdf","answer.pdf"),new("生徒A","教材A","1-200",50,2)),
            new("B/report.pdf",new("stage.pdf",null),new("生徒B","段階突破 化学","1-1",1,1,true)),
            new("C/report.pdf",new("reading.pdf",null),new("生徒C","長文教材","3-5",1,3))];
        var entries=BatchCompletedList.CreateEntries(successes);
        Assert.Equal(3,entries.Count);
        Assert.Equal("生徒A",entries[0].StudentName);
        Assert.Equal("教材A",entries[0].MaterialName);
        Assert.Equal("1-200",entries[0].Range);
        Assert.Equal("50",entries[0].QuestionCount);
        Assert.Equal("問題・解答",entries[0].Reason);
        Assert.Equal("問題・解答一体（段階突破）",entries[1].Reason);
        Assert.Equal("問題のみ（解答PDFなし）",entries[2].Reason);
        var text=string.Join('\n',BatchUnprocessedLayout.CreatePages(entries,completedList:true).SelectMany(p=>p).Select(l=>l.Text));
        Assert.Contains("教材A",text);
        Assert.Contains("生徒B",text);
        Assert.Contains("問題数：50",text);
        Assert.DoesNotContain("理由：",text);
    }

    [Fact]
    public void ZeroSuccessfulJobsDoesNotClaimThatAnythingWasCreated()
    {
        var page=Assert.Single(BatchUnprocessedLayout.CreatePages(BatchCompletedList.CreateEntries([]),completedList:true));
        Assert.Equal("作成できたテストはありません。",Assert.Single(page).Text);
    }
}
