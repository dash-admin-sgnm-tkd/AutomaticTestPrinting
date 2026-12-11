using AutomaticTestPrinting.Core.Services;

namespace AutomaticTestPrinting.Core.Tests;

public sealed class ManabieDirectReportTests : IDisposable
{
    private readonly string folder=Path.Combine(Path.GetTempPath(),"ManabieDirect-"+Guid.NewGuid().ToString("N"));
    private static ManabieReportReference Reference=>new("a1cTK00000TEST1YAA","ALR-123",new(2026,12,10));
    private static ManabieDirectSnapshot Snapshot=>new(Reference.LessonId,"確認生徒|英",true,true,
        [new("ターゲット1900","1001 ～ 1500","100","派生語"),new("依頼なし","1-10","--",""),
         new("大学入試はじめの英文読解ドリル","chapter1-1～chapter2-6","PDF2枚","")],
        [new("高校数学","日大","2020年度","第2回"),new("英語","MARCH","2021","1")],[]);
    [Fact]
    public void ReadsExplicitRequestsNotesAndMultipleStagesWithoutOcr()
    {
        var result=ManabieDirectReport.Parse(new(1,Reference,DateTimeOffset.UtcNow,Snapshot),"example.manabie.json");
        Assert.Equal("確認生徒",result.StudentName);
        Assert.Equal(Reference.DetailUrl,result.SourceUrl);
        Assert.Equal(4,result.TestRequests.Count);
        var normal=result.NormalTestRequests!;
        Assert.Equal("1001-1500",normal[0].Range);Assert.Equal(100,normal[0].QuestionCount);Assert.Equal("派生語",normal[0].MaterialNotes);
        Assert.Equal("1_1-2_6",normal[1].Range);Assert.True(normal[1].UsePdfPageCount);
        Assert.Contains(result.TestRequests,r=>r.MaterialName=="段階突破 数学 日大 2020年度 第2回");
        Assert.All(result.TestRequests,r=>Assert.True(r.RequiresReview));
    }
    [Fact]
    public void RejectsPartialOrMismatchedSnapshots()
    {
        foreach(var source in new[]{Snapshot with{HomeworkVerified=false},Snapshot with{StageVerified=false},Snapshot with{LessonId="another"}})
            Assert.Throws<InvalidDataException>(()=>ManabieDirectReport.Parse(new(1,Reference,DateTimeOffset.UtcNow,source),"x"));
    }
    [Fact]
    public void LeavesAmbiguousInstructionsForReview()
    {
        var source=Snapshot with{LessonName="特訓",Homework=[new("Vintage","14～16章","多めに","")],Stages=[]};
        var result=ManabieDirectReport.Parse(new(1,Reference,DateTimeOffset.UtcNow,source),"x");
        Assert.Equal(0,Assert.Single(result.TestRequests).QuestionCount);
        Assert.Contains("氏名",result.StudentName);Assert.NotEmpty(result.NormalTestReadWarning);
    }
    [Fact]
    public async Task SavesReloadsAndRemembersMovedReportsWithoutOverwriting()
    {
        var first=await ManabieDirectReport.SaveAsync(folder,Reference,Snapshot,default);
        Assert.True(ManabieDirectReport.WasImported(folder,Reference));
        Assert.Equal(4,ManabieDirectReport.Load(first).TestRequests.Count);
        var second=await ManabieDirectReport.SaveAsync(folder,Reference,Snapshot,default);
        Assert.NotEqual(first,second);Assert.True(File.Exists(first));
        File.Move(second,second+".processed");Assert.True(ManabieDirectReport.WasImported(folder,Reference));
        Assert.Equal(2,ReportSelectionService.CreateDistinct([first,first,"x.pdf","arbitrary.json"]).Count);
        File.SetLastWriteTimeUtc(first,DateTime.UtcNow.AddSeconds(-10));
        Assert.Equal(first,Assert.Single(ReportInboxService.Scan(folder).Reports).FullPath);
    }
    public void Dispose(){if(Directory.Exists(folder))Directory.Delete(folder,true);}
}
