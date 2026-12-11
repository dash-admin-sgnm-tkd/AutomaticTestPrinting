using System.Text;
using AutomaticTestPrinting.Core.Services;
using PdfSharp.Pdf;

namespace AutomaticTestPrinting.Core.Tests;

public sealed class ManabieReportImportTests : IDisposable
{
    private const string Id="a1cTK00000TEST1YAA";
    private readonly string _folder=Path.Combine(Path.GetTempPath(),"ManabieTest-"+Guid.NewGuid().ToString("N"));
    private static ManabieReportReference Reference=>new(Id,"ALR-123",new(2026,12,10));
    private static byte[] Pdf()
    {
        using var document=new PdfDocument();document.AddPage();using var output=new MemoryStream();document.Save(output);return output.ToArray();
    }
    [Fact]
    public void SelectsOnlySubmittedReportsWithinInclusiveDateRangeAndDeduplicates()
    {
        var row=new ManabieReportRow(Reference.DetailUrl,"ALR-123",["1","ALR-123","提出済","2026/12/10, 21:00","個別"]);
        var rows=ManabieReportImport.Select([row,row,row with{Cells=["下書き","2026/12/10, 21:00"]},row with{Cells=["提出済","2026/12/09, 21:00"]}],new(2026,12,10),new(2026,12,10));
        Assert.Equal(Reference,Assert.Single(rows));
        Assert.Empty(ManabieReportImport.Select([row with{Url=row.Url.Replace("administration.manabie.net","example.com",StringComparison.Ordinal)}],new(2026,12,1),new(2026,12,31)));
    }
    [Fact]
    public void RejectsUnexpectedDateColumnInsteadOfSilentlyMissingReports()
    {
        var row=new ManabieReportRow(Reference.DetailUrl,"ALR-123",["提出済","日付不明"]);
        Assert.Throws<InvalidDataException>(()=>ManabieReportImport.Select([row],new(2026,12,1),new(2026,12,31)));
    }
    [Fact]
    public void WrappedReportIdentifiersAndDatesStillSelectTheCorrectReport()
    {
        var row=new ManabieReportRow(Reference.DetailUrl,"ALR-\n123",["提出済","2026/12/10,\n21:00"]);
        Assert.Equal(Reference,Assert.Single(ManabieReportImport.Select([row],new(2026,12,10),new(2026,12,10))));
    }
    [Fact]
    public void CapturesOnlyCorrectTeacherPdfAndLesson()
    {
        var url="https://aver.my.site.com/lessonreportvforcesite/AverLessonReportPdf?lessonId="+Uri.EscapeDataString(Convert.ToBase64String(Encoding.UTF8.GetBytes(Id)))+"&userId=not-recorded";
        Assert.True(ManabieReportImport.IsTeacherPdfUrl(url,Id));
        Assert.False(ManabieReportImport.IsTeacherPdfUrl(url,"other-lesson"));
        Assert.False(ManabieReportImport.IsTeacherPdfUrl(url.Replace("AverLessonReportPdf","StudentPdf",StringComparison.Ordinal),Id));
        Assert.False(ManabieReportImport.IsTeacherPdfUrl(url.Replace("aver.my.site.com","aver.my.site.com.example.com",StringComparison.Ordinal),Id));
    }
    [Fact]
    public async Task MovingToProcessedDoesNotCauseRedownloadAndExplicitRedownloadPreservesExistingFile()
    {
        Directory.CreateDirectory(_folder);var store=new ManabieImportStore(_folder);var data=Pdf();
        var first=await store.SaveAsync(Reference,data,default);Assert.True(store.WasImported(Reference));
        var second=await store.SaveAsync(Reference,data,default);Assert.NotEqual(first,second);Assert.Equal(data,await File.ReadAllBytesAsync(first));
        File.Move(second,Path.Combine(_folder,"processed.pdf"));Assert.True(store.WasImported(Reference));
    }
    [Fact]
    public async Task HtmlOrDamagedPdfCannotBeRecordedAsSuccess()
    {
        Directory.CreateDirectory(_folder);var store=new ManabieImportStore(_folder);
        await Assert.ThrowsAsync<InvalidDataException>(()=>store.SaveAsync(Reference,Encoding.UTF8.GetBytes("<html>Login required</html>"),default));
        Assert.False(store.WasImported(Reference));Assert.Empty(Directory.GetFiles(_folder));
        var path=await store.SaveAsync(Reference,Pdf(),default);await File.WriteAllTextAsync(path,"damaged");Assert.False(store.WasImported(Reference));
    }
    [Fact]
    public async Task CancelledSaveLeavesNoPdfOrSuccessfulReceipt()
    {
        Directory.CreateDirectory(_folder);var store=new ManabieImportStore(_folder);using var cancellation=new CancellationTokenSource();cancellation.Cancel();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(()=>store.SaveAsync(Reference,Pdf(),cancellation.Token));
        Assert.Empty(Directory.GetFiles(_folder));Assert.False(store.WasImported(Reference));
    }
    [Fact]
    public async Task SameLessonWithAnotherReportIsNotMistakenForAnImportedReport()
    {
        Directory.CreateDirectory(_folder);var store=new ManabieImportStore(_folder);
        await store.SaveAsync(Reference,Pdf(),default);
        Assert.False(store.WasImported(Reference with{ReportId="ALR-124",Date=new(2026,12,17)}));
    }
    [Fact]
    public async Task ServerErrorPdfIsNotTreatedAsSuccessfulReport()
    {
        using var document=new PdfDocument();var page=document.AddPage();
        var font=new PdfSharp.Pdf.PdfDictionary(document);font.Elements.SetName("/Type","/Font");font.Elements.SetName("/Subtype","/Type1");font.Elements.SetName("/BaseFont","/Helvetica");
        var fonts=new PdfSharp.Pdf.PdfDictionary(document);fonts.Elements["/F1"]=font;page.Resources.Elements["/Font"]=fonts;
        page.Contents.AppendContent().CreateStream(Encoding.ASCII.GetBytes("BT /F1 12 Tf 20 700 Td (Cannot download Report) Tj ET"));
        using var output=new MemoryStream();document.Save(output);
        Directory.CreateDirectory(_folder);var store=new ManabieImportStore(_folder);
        await Assert.ThrowsAsync<InvalidDataException>(()=>store.SaveAsync(Reference,output.ToArray(),default));
        Assert.False(store.WasImported(Reference));Assert.Empty(Directory.GetFiles(_folder));
    }
    public void Dispose(){if(Directory.Exists(_folder))Directory.Delete(_folder,true);}
}
