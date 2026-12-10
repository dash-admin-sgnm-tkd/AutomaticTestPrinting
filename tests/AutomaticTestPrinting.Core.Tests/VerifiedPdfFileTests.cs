using AutomaticTestPrinting.Core.Services;

namespace AutomaticTestPrinting.Core.Tests;

public sealed class VerifiedPdfFileTests : IDisposable
{
    private readonly string _folder = Path.Combine(Path.GetTempPath(), "VerifiedPdf-" + Guid.NewGuid().ToString("N"));

    [Fact]
    public void SelectsVerifiedContentAmongDifferentFilesWithTheSameName()
    {
        Directory.CreateDirectory(Path.Combine(_folder,"a"));
        Directory.CreateDirectory(Path.Combine(_folder,"b"));
        var first = Path.Combine(_folder,"a","same.pdf");
        var second = Path.Combine(_folder,"b","same.pdf");
        File.WriteAllText(first,"partial copy");
        File.WriteAllText(second,"verified source");
        var hash = WorkbookResolutionService.GetHash(second);
        Assert.Equal(second,PdfFileResolutionService.Resolve("same.pdf",[first,second],hash));
        File.AppendAllText(second," changed");
        Assert.Throws<InvalidOperationException>(()=>PdfFileResolutionService.Resolve("same.pdf",[first,second],hash));
    }

    [Fact]
    public void UnverifiedDifferentCopiesStillRequireSelection()
    {
        Directory.CreateDirectory(Path.Combine(_folder,"a"));
        Directory.CreateDirectory(Path.Combine(_folder,"b"));
        var first=Path.Combine(_folder,"a","same.pdf");
        var second=Path.Combine(_folder,"b","same.pdf");
        File.WriteAllText(first,"first");
        File.WriteAllText(second,"other");
        Assert.Throws<InvalidOperationException>(()=>PdfFileResolutionService.Resolve("same.pdf",[first,second]));
    }

    public void Dispose() { if(Directory.Exists(_folder))Directory.Delete(_folder,true); }
}
