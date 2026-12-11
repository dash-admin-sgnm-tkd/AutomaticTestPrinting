using System.Globalization;
using System.Text.RegularExpressions;

namespace AutomaticTestPrinting.Core.Services;

/// <summary>One directory per import; legacy receipts remain readable in the selected root.</summary>
public static partial class ManabieImportBatch
{
    public static string Create(string root,DateOnly from,DateOnly to,DateTime? createdAt=null)
    {
        if(to<from)throw new ArgumentException("開始日と終了日を確認してください。",nameof(to));
        var now=createdAt??DateTime.Now;
        var name=$"Manabie_{from:yyyy-MM-dd}～{to:yyyy-MM-dd}_取得{now.ToString("yyyyMMdd_HHmmssfff",CultureInfo.InvariantCulture)}";
        Directory.CreateDirectory(root);
        var path=Path.Combine(root,name);
        for(var suffix=2;Directory.Exists(path)||File.Exists(path);suffix++)path=Path.Combine(root,name+$"_{suffix}");
        Directory.CreateDirectory(path);
        return path;
    }

    public static IReadOnlyList<string> Find(string root)
    {
        if(!Directory.Exists(root))return [];
        return Directory.EnumerateDirectories(root,"Manabie_*",SearchOption.TopDirectoryOnly)
            .Select(path=>(Path:path,Match:FolderName().Match(Path.GetFileName(path))))
            .Where(item=>item.Match.Success)
            .OrderByDescending(item=>item.Match.Groups[1].Value,StringComparer.Ordinal)
            .ThenByDescending(item=>item.Path,StringComparer.Ordinal)
            .Select(item=>item.Path).ToArray();
    }

    public static bool WasImported(string root,ManabieReportReference report,bool direct)
        => Directory.Exists(root)&&Find(root).Prepend(root).Any(folder=>direct
            ?ManabieDirectReport.WasImported(folder,report)
            :new ManabieImportStore(folder).WasImported(report));

    [GeneratedRegex(@"^Manabie_\d{4}-\d{2}-\d{2}～\d{4}-\d{2}-\d{2}_取得(\d{8}_\d{9})(?:_\d+)?$")]
    private static partial Regex FolderName();
}
