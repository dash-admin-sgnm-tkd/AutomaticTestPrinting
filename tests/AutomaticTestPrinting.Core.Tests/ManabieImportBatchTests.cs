using AutomaticTestPrinting.Core.Services;
using PdfSharp.Pdf;

namespace AutomaticTestPrinting.Core.Tests;

public sealed class ManabieImportBatchTests : IDisposable
{
    private readonly string root=Path.Combine(Path.GetTempPath(),"ManabieBatch-"+Guid.NewGuid().ToString("N"));
    private static ManabieReportReference Report=>new("a1cTK00000TEST1YAA","ALR-123",new(2026,12,10));
    private static ManabieDirectSnapshot Snapshot=>new(Report.LessonId,"検証|英",true,true,[new("教材","1-10","5","")],[],[]);
    [Fact]
    public void CreatesSeparateRunsWithoutTouchingLooseFilesAndSortsByImportTime()
    {
        Directory.CreateDirectory(root);File.WriteAllText(Path.Combine(root,"existing.pdf"),"keep");
        var time=new DateTime(2026,12,11,14,30,0);
        var first=ManabieImportBatch.Create(root,new(2026,12,7),new(2026,12,10),time);
        var second=ManabieImportBatch.Create(root,new(2026,12,7),new(2026,12,10),time);
        var latest=ManabieImportBatch.Create(root,new(2026,11,1),new(2026,11,2),time.AddSeconds(1));
        Assert.NotEqual(first,second);Assert.Contains("2026-12-07～2026-12-10",first);
        Assert.Equal(latest,ManabieImportBatch.Find(root)[0]);
        Assert.Equal("keep",File.ReadAllText(Path.Combine(root,"existing.pdf")));
        Directory.CreateDirectory(Path.Combine(root,"Manabie_無関係"));Assert.Equal(3,ManabieImportBatch.Find(root).Count);
    }
    [Fact]
    public async Task DirectReceiptsWorkAcrossRunsAndAfterMovingAProcessedFile()
    {
        var folder=ManabieImportBatch.Create(root,Report.Date,Report.Date);
        var saved=await ManabieDirectReport.SaveAsync(folder,Report,Snapshot,default);
        Assert.True(ManabieImportBatch.WasImported(root,Report,true));
        Assert.False(ManabieImportBatch.WasImported(root,Report,false));
        Assert.False(ManabieImportBatch.WasImported(root,Report with{ReportId="ALR-124"},true));
        File.SetLastWriteTimeUtc(saved,DateTime.UtcNow.AddSeconds(-10));
        Assert.Empty(ReportInboxService.Scan(root).Reports);
        Assert.Equal(saved,Assert.Single(ReportInboxService.Scan(folder).Reports).FullPath);
        File.Move(saved,saved+".processed");Assert.True(ManabieImportBatch.WasImported(root,Report,true));
    }
    [Fact]
    public async Task LegacyAndNewPdfReceiptsAreBothRecognized()
    {
        using var document=new PdfDocument();document.AddPage();using var output=new MemoryStream();document.Save(output);
        await new ManabieImportStore(root).SaveAsync(Report,output.ToArray(),default);
        var folder=ManabieImportBatch.Create(root,Report.Date,Report.Date);
        var next=Report with{ReportId="ALR-124"};
        var saved=await new ManabieImportStore(folder).SaveAsync(next,output.ToArray(),default);
        Assert.True(ManabieImportBatch.WasImported(root,Report,false));
        Assert.True(ManabieImportBatch.WasImported(root,next,false));
        await File.WriteAllTextAsync(saved,"damaged");Assert.False(ManabieImportBatch.WasImported(root,next,false));
    }
    [Fact]
    public async Task LegacyDirectReceiptPreventsDuplicateImportInANewFolder()
    {
        await ManabieDirectReport.SaveAsync(root,Report,Snapshot,default);
        ManabieImportBatch.Create(root,Report.Date,Report.Date);
        Assert.True(ManabieImportBatch.WasImported(root,Report,true));
    }
    public void Dispose(){if(Directory.Exists(root))Directory.Delete(root,true);}
}
