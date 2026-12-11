using AutomaticTestPrinting.Core.Services;

namespace AutomaticTestPrinting.Core.Tests;

public sealed class ManabieTeacherStoreTests : IDisposable
{
    private readonly string folder=Path.Combine(Path.GetTempPath(),"TeacherStore-"+Guid.NewGuid().ToString("N"));
    private static ManabieReportReference Report=>new("a1cTK00000TEST1YAA","ALR-123",new(2026,12,10));
    [Fact]
    public void NamesCanBeSupplementedWithoutChangingReportIdentity()
    {
        var path=Path.Combine(folder,"teachers.json");
        Assert.Empty(ManabieTeacherStore.Resolve(Report,path));
        ManabieTeacherStore.Save([new(Report,"講師 A")],path);Assert.Equal("講師 A",ManabieTeacherStore.Resolve(Report,path));
        ManabieTeacherStore.Save([new(Report,"講師 B")],path);Assert.Equal("講師 B",ManabieTeacherStore.Resolve(Report,path));
        Assert.Empty(ManabieTeacherStore.Resolve(Report with{ReportId="ALR-124"},path));
        Assert.Empty(ManabieTeacherStore.Resolve(Report with{Date=new(2026,12,17)},path));
    }
    public void Dispose(){if(Directory.Exists(folder))Directory.Delete(folder,true);}
}
