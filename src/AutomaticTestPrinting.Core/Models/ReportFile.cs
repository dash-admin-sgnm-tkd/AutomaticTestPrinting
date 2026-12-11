namespace AutomaticTestPrinting.Core.Models;

public sealed record ReportFile(string FullPath)
{
    public string FileName => Path.GetFileName(FullPath);
    public string KindLabel => FullPath.EndsWith(".manabie.json",StringComparison.OrdinalIgnoreCase)?"Manabie":"PDF";
}
