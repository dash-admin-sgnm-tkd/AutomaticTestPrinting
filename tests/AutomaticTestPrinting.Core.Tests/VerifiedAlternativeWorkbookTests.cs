using AutomaticTestPrinting.Core.Models;
using AutomaticTestPrinting.Core.Services;

namespace AutomaticTestPrinting.Core.Tests;

public sealed class VerifiedAlternativeWorkbookTests : IDisposable
{
    private readonly string _folder = Path.Combine(Path.GetTempPath(), "VerifiedAlternative-" + Guid.NewGuid().ToString("N"));

    [Fact]
    public void MissingOriginalUsesOnlyAnExplicitlyVerifiedAlternative()
    {
        Directory.CreateDirectory(_folder);
        var path = Path.Combine(_folder, "verified.xlsm");
        File.WriteAllText(path, "same edition verified structure");
        var profile = new ExcelTemplateProfile { WorkbookFileName = "original.xlsm",
            VerifiedAlternativeWorkbooks = new Dictionary<string,string> { ["verified.xlsm"] = WorkbookResolutionService.GetHash(path) } };
        Assert.Equal(path, WorkbookResolutionService.Resolve([_folder], profile).Path);
        File.AppendAllText(path, "different content");
        Assert.Null(WorkbookResolutionService.Resolve([_folder], profile).Path);
    }

    [Fact]
    public void ExistingOriginalAndSavedChoiceArePreserved()
    {
        Directory.CreateDirectory(_folder);
        var path = Path.Combine(_folder, "verified.xlsm");
        File.WriteAllText(path, "verified");
        var profile = new ExcelTemplateProfile { WorkbookFileName = "original.xlsm",
            VerifiedAlternativeWorkbooks = new Dictionary<string,string> { ["verified.xlsm"] = WorkbookResolutionService.GetHash(path) } };
        var original = Path.Combine(_folder, "original.xlsm");
        File.WriteAllText(original, "original");
        Assert.Equal(original, WorkbookResolutionService.Resolve([_folder], profile).Path);
        var choice = new WorkbookChoice("original.xlsm", WorkbookResolutionService.GetHash(original));
        File.Delete(original);
        Assert.Null(WorkbookResolutionService.Resolve([_folder], profile, choice).Path);
    }

    public void Dispose() { if (Directory.Exists(_folder)) Directory.Delete(_folder, true); }
}
